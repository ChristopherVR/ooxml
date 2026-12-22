import type { EditorCore } from './editor-core';
import { applyLink, linkAtSelection, removeLink } from './link-commands';
import {
	SearchController,
	type FindScope,
	type SearchOptions,
	type SearchStatus,
} from './search-controller';
import { editorSearchStories } from './search-story-host';

/** What a host dialog gets to edit the link at the selection. The host draws the dialog. */
export interface HyperlinkRequest {
	/** The link target at the selection, or null when the selection is not a link. */
	readonly href: string | null;
	/** The selected text, which becomes the link text. */
	readonly text: string;
	/** Applies `href`; `text` replaces the selection (or inserts at the caret) when given. */
	apply(href: string, text?: string): boolean;
	remove(): boolean;
}

/** Find and replace over the document. Find works while read-only; replace needs edit permission. */
export interface FindReplaceRequest {
	readonly status: SearchStatus;
	readonly canReplace: boolean;
	/**
	 * Without `scope`, searches the text being edited (the body, or an open header, footer or note).
	 * With one, searches that Find In choice across the document's stories (`all`: the body,
	 * headers and footers, footnotes, endnotes, comments and text boxes), opening a header, footer
	 * or note on its match.
	 */
	search(query: string, options?: SearchOptions, scope?: FindScope): SearchStatus;
	/** The Find In choices the document has (Main Document always), for a host's picker. */
	scopes(): Exclude<FindScope, 'all'>[];
	findNext(): boolean;
	findPrevious(): boolean;
	replaceOne(replacement: string): boolean;
	replaceAll(replacement: string): number;
}

/** A host picture picker hands the chosen file back through `insert`. */
export interface ImagePickerRequest {
	insert(file: File): Promise<boolean>;
}

/**
 * Host-owned workflows for the surface. Each is named like the PowerPoint building blocks'
 * `onOpen...` callbacks. A workflow without its callback reports as not enabled; the library never
 * mounts a dialog of its own in surface mode.
 */
export interface SurfaceHostActions {
	onOpenHyperlinkDialog?: ((request: HyperlinkRequest) => void) | undefined;
	onOpenFindReplace?: ((request: FindReplaceRequest) => void) | undefined;
	onOpenImagePicker?: ((request: ImagePickerRequest) => void) | undefined;
}

function hyperlinkRequest(core: EditorCore): HyperlinkRequest | undefined {
	const view = core.targetView();
	if (!view) return undefined;
	const { ranges } = view.state.selection;
	return {
		href: linkAtSelection(view)?.href ?? null,
		text: ranges
			.map(({ $from, $to }) => view.state.doc.textBetween($from.pos, $to.pos, ' '))
			.join(' '),
		apply: (href, text) => core.canEditBody() && applyLink(view, { href }, text),
		remove: () => core.canEditBody() && removeLink(view),
	};
}

function findReplaceRequest(core: EditorCore): FindReplaceRequest {
	const editing = new SearchController(() => core.targetView());
	const stories = new SearchController(() => core.view, editorSearchStories(core));
	let controller = editing;
	return {
		get status() {
			return controller.status;
		},
		get canReplace() {
			return core.canEditBody();
		},
		search: (query, options, scope) => {
			controller = scope ? stories : editing;
			if (scope && scope !== stories.status.scope) stories.setScope(scope);
			return controller.search(query, options);
		},
		scopes: () => stories.scopes(),
		findNext: () => controller.findNext() !== null,
		findPrevious: () => controller.findPrevious() !== null,
		replaceOne: (replacement) => core.canEditBody() && controller.replaceOne(replacement),
		replaceAll: (replacement) => (core.canEditBody() ? controller.replaceAll(replacement) : 0),
	};
}

/** Enabled flags and openers for the host's link, find/replace and picture workflows. */
export function wordHostActionProps(core: EditorCore) {
	// Evaluated at call time, so a retained callback follows permission and host changes.
	const ready = () => Boolean(core.targetView()) && !core.loading;
	const editable = () => ready() && core.canEditBody() && Boolean(core.targetView()?.editable);
	const linkEnabled = () => editable() && Boolean(core.surfaceActions.onOpenHyperlinkDialog);
	const findEnabled = () => ready() && Boolean(core.surfaceActions.onOpenFindReplace);
	const pictureEnabled = () => editable() && Boolean(core.surfaceActions.onOpenImagePicker);
	const supplied = core.surfaceActions;
	return {
		/** Which workflows the host supplied a callback for, whether or not they are usable now. */
		hostWorkflows: {
			hyperlink: Boolean(supplied.onOpenHyperlinkDialog),
			findReplace: Boolean(supplied.onOpenFindReplace),
			picture: Boolean(supplied.onOpenImagePicker),
		},
		canInsertLink: linkEnabled(),
		canFindReplace: findEnabled(),
		canInsertPicture: pictureEnabled(),
		/** Opens the host's link dialog for the selection. Returns false when not enabled. */
		openHyperlinkDialog: (): boolean => {
			const open = core.surfaceActions.onOpenHyperlinkDialog;
			const request = linkEnabled() && open ? hyperlinkRequest(core) : undefined;
			if (!request || !open) return false;
			open(request);
			return true;
		},
		/** Opens the host's find and replace workflow. Returns false when not enabled. */
		openFindReplace: (): boolean => {
			const open = core.surfaceActions.onOpenFindReplace;
			if (!findEnabled() || !open) return false;
			open(findReplaceRequest(core));
			return true;
		},
		/** Opens the host's picture picker. Returns false when not enabled. */
		openImagePicker: (): boolean => {
			const open = core.surfaceActions.onOpenImagePicker;
			if (!pictureEnabled() || !open) return false;
			open({
				insert: (file) =>
					editable() ? core.inserts.insertPictureFile(file) : Promise.resolve(false),
			});
			return true;
		},
	};
}
