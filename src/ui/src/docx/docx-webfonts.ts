/**
 * Word's webfont fallback: the `googleFonts` option of `<docx-editor>` when the host sets it,
 * otherwise the reader's Trust Center choice (`font-downloads.ts`, off until turned on), joined by
 * the shared `effectiveFontDownloads` rule. When on, the families a document draws that the reader has neither installed nor embedded
 * (a document's embedded fonts, `w:embed*`, are registered from its own package first and count as
 * embedded: nothing is requested for them) are requested
 * from the Google Fonts CSS2 API, or the host's mirror, through one managed `<link>` per editor;
 * a family the catalogue does not serve under its own name ("Calibri") is requested as its
 * metric-compatible clone ("Carlito"), which Word's font stacks (`cssFontStack`) already list
 * after the document font in both measurement and paint.
 *
 * Which runs and families is `collectDocxWebfontRuns` (core); the browser side is
 * `fonts/webfonts`. This module only joins them to the element's option.
 *
 * @module docx/docx-webfonts
 */
import type { DocumentModel } from 'ooxml-core/docx';
import type { Transaction } from 'prosemirror-state';
import { Mark } from 'prosemirror-model';
import { ReplaceAroundStep, ReplaceStep, type Step } from 'prosemirror-transform';
import { collectDocxWebfontRuns } from 'ooxml-core/docx/layout';
import {
	resolveGoogleFontsCss2Base,
	type GoogleFontsOption,
	type WebfontRun,
} from 'ooxml-core/text';
import {
	prefetchLinkId,
	syncGoogleWebfontStylesheet,
	webfontRunsKey,
	type WebfontReadiness,
} from '../fonts/webfonts-browser';
import type { PrepareWebfontsOptions } from '../fonts/webfont-request';
import { prefetchWebfontsLazily, prepareWebfontsLazily } from '../fonts/webfonts-lazy';
import { effectiveFontDownloads, fontDownloadLock } from '../fonts/font-download-policy';
import { DocxEmbeddedFonts } from './embedded-fonts';
import { readerAllowsFontDownloads, setReaderAllowsFontDownloads } from './font-downloads';

/** Prefix of each editor's managed `<link>` id (`docx-editor-webfonts-1`, ...). */
export const DOCX_WEBFONT_LINK_PREFIX = 'docx-editor-webfonts';

const OFF: WebfontReadiness = { href: null, families: [], unavailable: [], timedOut: false };

/** The CSS2 base `option` requests, or `null` (off). Unset is off in Word. */
export function docxGoogleFontsBase(option: GoogleFontsOption | undefined): string | null {
	return resolveGoogleFontsCss2Base(option, null, 'docx-editor');
}

/** The document's runs, or none when the model cannot be read (the fallback never throws). */
function runsOf(model: DocumentModel): WebfontRun[] {
	try {
		return collectDocxWebfontRuns(model);
	} catch {
		return [];
	}
}

export type DocxWebfontWaitOptions = Pick<
	PrepareWebfontsOptions,
	'timeoutMs' | 'progressDelayMs' | 'onProgress' | 'isLocallyInstalled'
>;

let instances = 0;

/**
 * Whether `transactions` only replaced content (typing, deleting, pasting, splitting paragraphs,
 * and undoing any of them): no mark, attribute or wrapping step that could pick a new font.
 */
export function replacesTextOnly(transactions: readonly Transaction[]): boolean {
	return transactions.every((transaction) =>
		transaction.steps.every(
			(step, index) => step instanceof ReplaceStep || renamesNode(transaction, step, index),
		),
	);
}

/**
 * Whether `step` gave one node a new id and nothing else, as the editor does to the second half
 * of a split paragraph (`setNodeMarkup`); undoing a split brings the step back.
 */
function renamesNode(transaction: Transaction, step: Step, index: number): boolean {
	if (!(step instanceof ReplaceAroundStep)) return false;
	const { from, to, gapFrom, gapTo, insert, slice } = step;
	const before = transaction.docs[index]?.nodeAt(from);
	const after = slice.content.firstChild;
	if (
		!before ||
		!after ||
		slice.content.childCount !== 1 ||
		slice.openStart ||
		slice.openEnd ||
		insert !== 1 ||
		gapFrom !== from + 1 ||
		gapTo !== to - 1 ||
		to !== from + before.nodeSize ||
		after.type !== before.type ||
		!Mark.sameSet(after.marks, before.marks)
	)
		return false;
	const keys = new Set([...Object.keys(before.attrs), ...Object.keys(after.attrs)]);
	return [...keys].every((key) => key === 'id' || before.attrs[key] === after.attrs[key]);
}

/** How long editing must pause before the document's fonts are checked again. */
export const WEBFONT_REFRESH_DELAY_MS = 400;

/** Runs `task` when the page is idle (soon, where there is no idle callback). */
function whenIdle(task: () => void): void {
	if (typeof requestIdleCallback === 'function') requestIdleCallback(task, { timeout: 2000 });
	else setTimeout(task);
}

/**
 * One editor's webfont state: the host's option and its own `<link>`, so two editors on a page
 * (the suite's tabs) never replace each other's stylesheet.
 */
export class DocxWebfonts {
	/** The host's `googleFonts` value; unset leaves the choice to the reader. */
	option: GoogleFontsOption | undefined;
	readonly linkId = `${DOCX_WEBFONT_LINK_PREFIX}-${++instances}`;
	#lastKey: string | undefined;
	/** The faces the open document embeds, registered for as long as it is open. */
	readonly embedded = new DocxEmbeddedFonts();
	#embeddedFor: readonly unknown[] | undefined;
	#scheduled: ReturnType<typeof setTimeout> | undefined;

	/** The CSS2 base the loader uses: the host's value, else the reader's Trust Center choice. */
	base(): string | null {
		return docxGoogleFontsBase(effectiveFontDownloads(this.option, readerAllowsFontDownloads()));
	}

	/** Registers the document's embedded faces once per document (its font list is the identity). */
	async #loadEmbedded(doc: Document, model: DocumentModel): Promise<void> {
		if (this.#embeddedFor === model.embeddedFonts && this.#embeddedFor !== undefined) return;
		this.#embeddedFor = model.embeddedFonts ?? [];
		await this.embedded.load(doc, model);
	}

	/**
	 * Point this editor's `<link>` at the faces `model` needs and wait (bounded) for them; with
	 * the option off the `<link>` is removed and nothing is requested. Never rejects.
	 */
	async prepare(
		doc: Document | undefined,
		model: DocumentModel,
		wait: DocxWebfontWaitOptions = {},
	): Promise<WebfontReadiness> {
		if (!doc?.head) return OFF;
		await this.#loadEmbedded(doc, model);
		const base = this.base();
		if (base === null) {
			this.#lastKey = undefined;
			syncGoogleWebfontStylesheet(doc, this.linkId, null);
			return OFF;
		}
		const runs = runsOf(model);
		this.#lastKey = webfontRunsKey(base, runs);
		try {
			return await prepareWebfontsLazily(
				{
					document: doc,
					linkId: this.linkId,
					runs,
					embedded: this.embedded.families,
					base,
					...wait,
				},
				() => this.base(),
			);
		} catch {
			return OFF;
		}
	}

	/**
	 * Requests newly picked fonts while editing without touching the stylesheet when the document's
	 * font set has not changed. Never rejects.
	 */
	refreshIfChanged(doc: Document | undefined, model: DocumentModel): Promise<WebfontReadiness> {
		if (!doc?.head) return Promise.resolve(OFF);
		const base = this.base();
		if (base === null) return Promise.resolve(OFF);
		const runs = runsOf(model);
		const key = webfontRunsKey(base, runs);
		if (key === this.#lastKey) return Promise.resolve(OFF);
		this.#lastKey = key;
		return prepareWebfontsLazily(
			{
				document: doc,
				linkId: this.linkId,
				runs,
				embedded: this.embedded.families,
				base,
			},
			() => this.base(),
		).catch(() => OFF);
	}

	/**
	 * {@link refreshIfChanged} after an edit. Collecting the runs walks the whole document, too slow
	 * to repeat on every keystroke of a long one, so typed, deleted and pasted text (`immediate`
	 * false) is checked once editing pauses, on an idle callback: a face new text needs is still
	 * requested a moment after the pause. A picked font or style (`immediate`) is requested at once.
	 * `model` is read when the check runs; `undefined` (the editor has gone) skips it.
	 */
	refreshAfterEdit(
		doc: Document | undefined,
		model: () => DocumentModel | undefined,
		immediate: boolean,
	): void {
		if (!doc?.head) return;
		clearTimeout(this.#scheduled);
		this.#scheduled = undefined;
		const check = () => {
			const current = model();
			if (current) void this.refreshIfChanged(doc, current);
		};
		if (immediate) check();
		else
			this.#scheduled = setTimeout(() => {
				this.#scheduled = undefined;
				whenIdle(check);
			}, WEBFONT_REFRESH_DELAY_MS);
	}

	/**
	 * Start downloading the faces `bytes` declares before it is parsed (see `prefetchWebfonts`),
	 * so they are usually ready when {@link prepare} waits. Never throws.
	 */
	prefetch(doc: Document | undefined, bytes: Uint8Array | ArrayBuffer): void {
		if (!doc?.head) return;
		prefetchWebfontsLazily(
			{
				document: doc,
				linkId: this.linkId,
				bytes,
				base: this.base(),
			},
			() => this.base(),
		);
	}

	/** Whether this editor's `<link>` (or its early `-prefetch` one) is in `doc`. */
	linked(doc: Document | undefined): boolean {
		return Boolean(
			doc?.getElementById(this.linkId) ?? doc?.getElementById(prefetchLinkId(this.linkId)),
		);
	}
}

/** What {@link refreshDocxWebfonts} needs from the editor. */
export interface DocxWebfontHost {
	readonly element: HTMLElement;
	readonly webfonts: DocxWebfonts;
	readonly model: DocumentModel;
	readonly shell: { printLayout?: { remeasure(): void } };
}

/**
 * Bring the webfonts up to date for the document already on screen (a document set without
 * `load`, or the option changed). Faces that arrive fire `document.fonts` `loadingdone`, on which
 * Print Layout measures again and the run decorations refresh; a stylesheet that was removed
 * takes its faces away without that event, so Print Layout is told to measure again here.
 */
export async function refreshDocxWebfonts(host: DocxWebfontHost): Promise<void> {
	const doc = host.element.ownerDocument;
	const had = host.webfonts.linked(doc);
	await host.webfonts.prepare(doc, host.model);
	if (had && !host.webfonts.linked(doc)) host.shell.printLayout?.remeasure();
}

/** The Trust Center toggle as File > Options shows it: the host's value, locked, or the reader's. */
export function fontDownloadOptions(webfonts: DocxWebfonts): {
	allowFontDownloads: boolean;
	fontDownloadsLocked: boolean;
} {
	const locked = fontDownloadLock(webfonts.option);
	return {
		allowFontDownloads: locked ?? readerAllowsFontDownloads(),
		fontDownloadsLocked: locked !== undefined,
	};
}

/**
 * Records the reader's choice and applies it to the open document at once: on requests its
 * fonts, off removes the stylesheets and measures again. A host's value wins, so nothing changes
 * then.
 */
export function setFontDownloads(host: DocxWebfontHost, allow: boolean): void {
	if (fontDownloadLock(host.webfonts.option) !== undefined) return;
	setReaderAllowsFontDownloads(allow);
	void refreshDocxWebfonts(host);
}
