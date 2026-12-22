/**
 * A copy of the slides that loaded, for a deck whose load failed after the user had edited it.
 *
 * The file on disk still holds every slide, so nothing may replace it: the copy goes out under its
 * own name, as a new document. It is read back before it is delivered, so the user is never told
 * of a copy that does not open or that holds other than the slides on screen.
 *
 * @module loader/incomplete-deck-copy
 */
import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxDeckSettings, PptxSlide } from 'ooxml-core/pptx';

import { deliverPresentationResult } from '../export/presentation-save';
import type { DocumentStorage } from '../export/presentation-save';
import { isPendingSlide } from '../render/controller/progressive-deck-controller';
import { saveDeckWithPassword } from '../render/deck-save-encryption';
import type { DeckSaveIntent } from '../render/deck-save-encryption';
import { savedPresentationFileName } from '../render/presentation-file-kinds';
import { presentationCopies } from '../render/vba-save';

/** What a binding holds of the edited deck. */
export interface IncompleteDeckCopy {
	/** The live slides with their master and layout shapes; unparsed ones are left out here. */
	slides: readonly PptxSlide[];
	/** The deck-wide settings as the user has them now. */
	settings: PptxDeckSettings;
	/** File > Info > Protect Presentation: a protected deck is never copied in the clear. */
	intent?: DeckSaveIntent | undefined;
	/** The name of the file that did not load. */
	sourceName?: string | null | undefined;
	storage?: DocumentStorage | null | undefined;
}

/** What the notice tells the user of the copy. */
export interface IncompleteDeckCopyResult {
	fileName: string;
	slides: number;
}

export async function saveIncompleteDeckCopy(
	handler: PptxHandler,
	copy: IncompleteDeckCopy,
): Promise<IncompleteDeckCopyResult> {
	const slides = copy.slides.filter((slide) => !isPendingSlide(slide));
	if (slides.length === 0) throw new Error('No slide of this presentation has loaded.');
	const missing = copy.slides.filter(isPendingSlide);
	const missingIds = new Set(missing.map((slide) => slide.slideId));
	const missingRIds = new Set(missing.map((slide) => slide.rId));
	const { password, passwordProtected } = copy.intent ?? {};
	const { settings } = copy;
	const bytes = await saveDeckWithPassword(
		handler,
		slides,
		{
			headerFooter: settings.headerFooter,
			presentationProperties: settings.presentationProperties,
			viewProperties: settings.viewProperties,
			coreProperties: settings.coreProperties,
			appProperties: settings.appProperties,
			customProperties: settings.customProperties,
			incompleteCopy: true,
			outputFormat: 'pptx',
			sections: (settings.sections ?? []).map((section) => ({
				...section,
				slideIds: section.slideIds.filter((id) => !missingIds.has(id)),
			})),
			customShows: (settings.customShows ?? []).map((show) => ({
				...show,
				slideRIds: show.slideRIds.filter((id) => !missingRIds.has(id)),
			})),
		},
		{ password, passwordProtected },
	);
	await assertOpens(bytes, slides.length, passwordProtected === false ? undefined : password);
	// Never the document that was opened: a host storage is asked to keep the original.
	presentationCopies.add(bytes);
	const name = savedPresentationFileName(copy.sourceName).replace(/\.pptx$/iu, '-incomplete.pptx');
	const { fileName } = await deliverPresentationResult({
		storage: copy.storage,
		bytes,
		format: 'pptx',
		fileName: name,
		sourceName: copy.sourceName ?? undefined,
		reason: 'saveAs',
	});
	return { fileName, slides: slides.length };
}

async function assertOpens(
	bytes: Uint8Array,
	slides: number,
	password: string | null | undefined,
): Promise<void> {
	const check = new PptxHandler();
	try {
		const { buffer, byteOffset, byteLength } = bytes;
		const loaded = await check.load(
			buffer.slice(byteOffset, byteOffset + byteLength) as ArrayBuffer,
			password ? { password } : {},
		);
		if (loaded.slides.length !== slides) {
			throw new Error('The copy does not hold every slide that loaded.');
		}
	} finally {
		check.dispose();
	}
}
