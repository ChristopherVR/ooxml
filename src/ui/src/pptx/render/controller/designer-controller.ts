/**
 * Design > Designer, shared by all five bindings: whether the Design Ideas pane is open.
 *
 * The pane, its texts and the engine load when it first opens (`designer/designer-session`). A
 * binding creates one controller, calls {@link DesignerController.sync} whenever the slide, the
 * selection of slides, the people on it or the mode changed, and gives the ribbon its state.
 *
 * @module render/controller/designer-controller
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { DesignerOptions } from 'ooxml-core/pptx/designer';

import type { DesignerSession } from '../../designer/designer-session';
import { loadForCommand } from '../../on-demand-loader';
import type { PptxController } from './controller';
import { createControllerStore } from './controller';

/** What the viewer around the pane shows now. Read in the task of a `sync()`. */
export interface DesignerView {
	/** The slide on screen, with its own elements. */
	slide: PptxSlide | undefined;
	/** What the slide shows of its layout and master, behind its own elements. */
	templates: readonly PptxElement[] | undefined;
	slideCount: number;
	canvasSize: { width: number; height: number };
	themeColorMap: Readonly<Record<string, string>> | undefined;
	/** The slide can be edited now: not read-only, no slide show, no master view. */
	canEdit: boolean;
	/** Someone else has this slide open in a shared session. */
	isShared: boolean;
}

export interface DesignerHost {
	/** The viewer's root element, which holds the editor body. */
	root(): HTMLElement | null;
	view(): DesignerView;
	/** `customization.designer`. */
	options(): DesignerOptions | undefined;
	locale(): string | undefined;
	translate(key: string): string;
	/** Puts `elements` on the slide in one undo step and selects nothing. */
	apply(slideId: string, elements: PptxElement[]): void;
	/**
	 * The Format pane, which Designer takes the place of. It is really closed meanwhile: a command
	 * that opens it then does so, instead of finding it open behind Designer.
	 */
	formatPane?: { isOpen(): boolean; setOpen(isOpen: boolean): void };
}

export interface DesignerState {
	readonly isOpen: boolean;
}

export interface DesignerController extends PptxController<DesignerState> {
	toggle(): void;
	close(): void;
	/** Call after anything {@link DesignerHost.view} tells changed. Costs nothing while closed. */
	sync(): void;
	/** The viewer is gone. */
	dispose(): void;
}

export function createDesignerController(host: DesignerHost): DesignerController {
	const store = createControllerStore<DesignerState>({ isOpen: false });
	let session: DesignerSession | undefined;
	let loading: AbortController | undefined;
	let hasClosedFormat = false;
	/** A binding may tell only after its next render that the Format pane is closed. */
	let isFormatClosed = false;
	const isOffered = (): boolean => host.options()?.enabled !== false;

	/** `isReplaced`: by a pane that opened, so the Format pane stays closed. */
	const end = (isReplaced: boolean): void => {
		loading?.abort();
		loading = undefined;
		session?.end();
		session = undefined;
		if (store.getSnapshot().isOpen) store.set({ isOpen: false });
		const isBack = hasClosedFormat && !isReplaced;
		hasClosedFormat = false;
		if (isBack) host.formatPane?.setOpen(true);
	};
	const close = (): void => end(false);

	const open = async (): Promise<void> => {
		const root = host.root();
		if (!root || !isOffered() || !host.view().canEdit) return;
		const own = new AbortController();
		loading = own;
		store.set({ isOpen: true });
		const code = await loadForCommand(() => import('../../designer/designer-session'), {
			host: root,
			title: host.translate('pptx.ribbon.designIdeas'),
			translate: (key) => host.translate(key),
			signal: own.signal,
		});
		if (loading !== own) return;
		loading = undefined;
		if (!code) return close();
		session = code.startDesignerSession(host, close, () => end(true));
		hasClosedFormat = host.formatPane?.isOpen() ?? false;
		isFormatClosed = !hasClosedFormat;
		if (hasClosedFormat) host.formatPane?.setOpen(false);
	};

	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		toggle() {
			if (store.getSnapshot().isOpen) close();
			else void open();
		},
		close,
		sync() {
			if (!store.getSnapshot().isOpen) return;
			// Read here even while the pane loads: a reactive scope then runs again for all of it.
			host.view();
			host.locale();
			const isFormatOpen = host.formatPane?.isOpen() ?? false;
			if (!isOffered()) return close();
			if (!session) return;
			if (isFormatOpen && isFormatClosed) return end(true);
			isFormatClosed ||= !isFormatOpen;
			session.update();
		},
		dispose: () => end(true),
	};
}
