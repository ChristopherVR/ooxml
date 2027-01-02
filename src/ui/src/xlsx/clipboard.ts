// System clipboard integration for the grid, through the core's copy/paste payloads. Copy writes
// text/plain (TSV) and text/html; paste prefers the internal payload (formats, formulas, cut),
// then text/html (a table), then text/plain. Keyboard copy/paste use the native clipboard events
// of the grid's focus sink, which need no permission; menu commands use the async Clipboard API.
import {
	CUT_MULTIPLE,
	parseHtmlTable,
	pasteAreas,
	type CellRange,
	type ClipboardPayload,
	type PasteRequest,
} from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { readClipboard, writeClipboard, type PasteData } from './system-clipboard';
import { customizationOf } from './customization';
import {
	copyObjects,
	heldObjects,
	holdObjects,
	NOT_CUT,
	pasteObjects,
	type CopiedObjects,
} from './clipboard-object';

type GridCopy = ClipboardPayload | CopiedObjects;

interface Taken {
	payload: GridCopy;
	/** Takes cut objects off the sheet. Cut cells go when they are pasted. */
	remove?: (() => boolean) | undefined;
}

export interface ClipboardHost {
	ctx: EditorContext;
	/** The focus sink textarea (native copy/cut/paste events fire on it). */
	sink: HTMLTextAreaElement;
	isEditing(): boolean;
	/** Shows (or clears) the marching-ants marquee. */
	setMarquee(range: CellRange | undefined, sheet: number): void;
	/** Selects the pasted range. */
	selectRange(range: CellRange): void;
}

/** The range the marching ants run around (the copied or cut cells), on a sheet. */
export interface CopyMarquee {
	range: CellRange;
	sheet: number;
}

export interface GridClipboard {
	/**
	 * Routes the native copy, cut and paste events of another focus target (the Page Layout view)
	 * through this same clipboard (`accept` skips events, such as those of an editor inside it);
	 * returns the detach function.
	 */
	attach(target: EventTarget, accept?: (event: ClipboardEvent) => boolean): () => void;
	/** The marquee now shown, and a subscription to its changes (returns the unsubscribe function). */
	marquee(): CopyMarquee | undefined;
	onMarquee(listener: (marquee: CopyMarquee | undefined) => void): () => void;
	/** Keeps the selection for a paste. Objects that are cut stay until the clipboard has them. */
	copy(cut: boolean): GridCopy | undefined;
	/** On the key press: makes sure the browser fires its copy or cut event, which does the work. */
	prepareNativeCopy(cut: boolean): void;
	writeSystem(cut: boolean): Promise<boolean>;
	pasteSystem(mode?: PasteRequest): Promise<boolean>;
	paste(data: PasteData, mode?: PasteRequest): boolean;
	clearMarquee(): boolean;
	internal(): ClipboardPayload | undefined;
	/** The embedded objects Paste would paste now: still on the system clipboard, if it can be read. */
	objects(): Promise<CopiedObjects | undefined>;
	destroy(): void;
}

const objectMarker = (html: string | undefined): string | undefined =>
	html?.match(/<span\s+(data-xlsx-object="\d{1,10}(?:-\d{1,10}){3}")/i)?.[1];

const normalize = (text: string): string => text.replace(/\r\n/g, '\n').replace(/\n+$/, '');

export function createGridClipboard(host: ClipboardHost): GridClipboard {
	const { ctx, sink } = host;
	let internal: ClipboardPayload | undefined;
	let internalSheet = 0;
	let writing: GridCopy | undefined;
	/** What was copied last. Copying cells in any editor of the page lets go of the objects. */
	const latest = (): GridCopy | undefined => heldObjects() ?? internal;
	let marquee = false;
	let shown: CopyMarquee | undefined;
	const listeners = new Set<(marquee: CopyMarquee | undefined) => void>();
	const setMarquee = (range: CellRange | undefined, sheet: number) => {
		shown = range ? { range, sheet } : undefined;
		host.setMarquee(range, sheet);
		for (const listener of listeners) listener(shown);
	};

	const lastRange = (): CellRange | undefined => {
		const ranges = ctx.selection.get().ranges;
		return ranges[ranges.length - 1];
	};

	// `capabilities.copy` hides Copy and Cut: they then do nothing, as in Word and Visio, so no
	// marquee and no internal payload for a paste inside the workbook either.
	const refused = (cut: boolean) =>
		customizationOf(ctx).commands.has(cut ? 'edit.cut' : 'edit.copy');

	const copy = (cut: boolean): Taken | undefined => {
		if (refused(cut)) return undefined;
		const session = ctx.session();
		const range = lastRange();
		if (!session) return undefined;
		const ranges = ctx.selection.get().ranges;
		const sheet = ctx.activeSheet();
		let payload: ClipboardPayload;
		try {
			const objects = copyObjects(ctx, session, cut);
			if (objects) {
				clearMarquee();
				internal = undefined;
				holdObjects(objects.copied);
				return { payload: objects.copied, remove: objects.remove };
			}
			if (!range) return undefined;
			// Several areas copy when they share rows or columns (Excel's rule); they cannot be cut.
			if (ranges.length > 1 && cut) throw new RangeError(CUT_MULTIPLE);
			payload =
				ranges.length > 1
					? session.copyAreas(sheet, ranges)
					: cut && !ctx.readOnly()
						? session.cut(sheet, range)
						: session.copy(sheet, range);
		} catch (error) {
			ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'warning');
			return undefined;
		}
		internal = payload;
		holdObjects(undefined);
		internalSheet = sheet;
		marquee = true;
		setMarquee(ranges.length > 1 ? (ranges[0] ?? range) : range, sheet);
		return { payload };
	};

	const clearMarquee = (): boolean => {
		if (!marquee) return false;
		marquee = false;
		if (internal?.cut) internal = { ...internal, cut: false };
		setMarquee(undefined, internalSheet);
		return true;
	};

	const apply = (payload: ClipboardPayload | string, mode: PasteRequest): boolean => {
		const session = ctx.session();
		const at = lastRange();
		if (!session || !at || ctx.readOnly()) return false;
		const areas = ctx.selection.get().ranges;
		try {
			const wasCut = typeof payload !== 'string' && payload.cut;
			const range =
				areas.length > 1
					? pasteAreas(session, ctx.activeSheet(), areas, payload, mode)
					: session.paste(ctx.activeSheet(), at, payload, mode);
			host.selectRange(range);
			if (typeof payload !== 'string' && wasCut) {
				internal = { ...payload, cut: false };
				clearMarquee();
			}
			return true;
		} catch (error) {
			ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), 'warning');
			return false;
		}
	};

	const pasteInternal = (mode: PasteRequest): boolean => {
		const objects = heldObjects();
		if (objects) return pasteObjects(ctx, objects, mode);
		return !!internal && apply(internal, mode);
	};

	const paste = (data: PasteData, mode: PasteRequest = 'all'): boolean => {
		// A quick Ctrl+V in Page Layout can still see the previous system clipboard item.
		if (writing && writing === latest()) return pasteInternal(mode);
		const text = data.text ?? '';
		const marker = objectMarker(data.html);
		if (marker) {
			if (marker === heldObjects()?.marker) return pasteInternal(mode);
			ctx.toast(
				ctx.t('This embedded object is no longer available. Copy it again in this window.'),
				'info',
			);
			return false;
		}
		if (internal && (text === '' || normalize(text) === normalize(internal.tsv)))
			return apply(internal, mode);
		const workbook = ctx.workbook();
		if (data.html && workbook) {
			const base = workbook.styles[0];
			const cells = base
				? parseHtmlTable(data.html, base, { date1904: workbook.date1904 })
				: undefined;
			if (cells && cells.rows > 0) return apply({ tsv: text, html: data.html, cells }, mode);
		}
		if (text) return apply(text, mode);
		return false;
	};

	const onCopy = (event: ClipboardEvent) => {
		// `capabilities.copy` off: nothing leaves the workbook, not even through the browser.
		if (refused(event.type === 'cut')) {
			event.preventDefault();
			return;
		}
		if (host.isEditing()) return;
		const taken = copy(event.type === 'cut');
		sink.value = '';
		event.preventDefault();
		if (!taken || !event.clipboardData) return;
		event.clipboardData.setData('text/plain', taken.payload.tsv);
		event.clipboardData.setData('text/html', taken.payload.html);
		taken.remove?.();
	};
	const onPaste = (event: ClipboardEvent) => {
		if (host.isEditing()) return;
		event.preventDefault();
		const data = event.clipboardData;
		paste({ html: data?.getData('text/html') ?? '', text: data?.getData('text/plain') ?? '' });
	};
	const attached = new Set<() => void>();
	const attach = (
		target: EventTarget,
		accept: (event: ClipboardEvent) => boolean = () => true,
	): (() => void) => {
		const copyListener = ((event: ClipboardEvent) =>
			accept(event) && onCopy(event)) as EventListener;
		const pasteListener = ((event: ClipboardEvent) =>
			accept(event) && onPaste(event)) as EventListener;
		target.addEventListener('copy', copyListener);
		target.addEventListener('cut', copyListener);
		target.addEventListener('paste', pasteListener);
		const detach = () => {
			attached.delete(detach);
			target.removeEventListener('copy', copyListener);
			target.removeEventListener('cut', copyListener);
			target.removeEventListener('paste', pasteListener);
		};
		attached.add(detach);
		return detach;
	};
	const detachSink = attach(sink);

	return {
		attach,
		marquee: () => shown,
		onMarquee(listener) {
			listeners.add(listener);
			return () => void listeners.delete(listener);
		},
		copy: (cut) => copy(cut)?.payload,
		clearMarquee,
		paste,
		internal: () => internal,
		async objects() {
			const copy = heldObjects();
			if (!copy || writing === copy) return copy;
			try {
				const data = await readClipboard();
				return !data || objectMarker(data.html) === copy.marker ? copy : undefined;
			} catch {
				return copy;
			}
		},
		prepareNativeCopy(cut) {
			if (refused(cut)) return;
			// A non-empty selection in the focused textarea makes every browser fire copy / cut.
			sink.value = ' ';
			sink.select();
		},
		async writeSystem(cut) {
			// `capabilities.copy` off: Ctrl+C in Page Layout view writes here, past the copy event
			// gate; `copy` refuses it.
			const taken = copy(cut);
			if (!taken) return false;
			const { payload, remove } = taken;
			writing = payload;
			try {
				const written = await writeClipboard(payload);
				// Without the marker, Ctrl+V could not bring the objects back. They stay.
				if (remove && written !== 'html') {
					ctx.toast(ctx.t(NOT_CUT), 'warning');
					return false;
				}
				return remove ? remove() : !!written;
			} finally {
				if (writing === payload) writing = undefined;
			}
		},
		async pasteSystem(mode = 'all') {
			const session = ctx.session();
			if (writing && writing === latest()) return pasteInternal(mode);
			let data: PasteData | undefined;
			try {
				data = await readClipboard();
			} catch {
				if (session !== ctx.session()) return false;
				if (latest()) return pasteInternal(mode);
				ctx.toast(
					ctx.t("The browser didn't allow access to the clipboard. Use Ctrl+V to paste."),
					'warning',
				);
				return false;
			}
			if (session !== ctx.session()) return false;
			return data ? paste(data, mode) : pasteInternal(mode);
		},
		destroy() {
			internal = writing = undefined;
			detachSink();
			for (const detach of [...attached]) detach();
			listeners.clear();
		},
	};
}
