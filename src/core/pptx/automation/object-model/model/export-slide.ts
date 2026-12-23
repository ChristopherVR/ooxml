/** `slide.exportAsBase64()`: a presentation with that slide alone. */
import { encodeBase64 } from '../../../../digest/base64';
import type { PptxSlide } from '../../../core/types/presentation';
import type { DeckTransaction } from '../runtime/deck-transaction';

export async function exportSlide(slide: PptxSlide, transaction: DeckTransaction): Promise<string> {
	const index = (await transaction.deck()).slides.indexOf(slide);
	// Changes made before in the same batch are part of the slide.
	const bytes = await transaction.flush();
	transaction.countSave();
	const { singleSlidePackage } = await import('../../../core/builders/sdk/single-slide-package');
	const file = await singleSlidePackage(bytes, index);
	transaction.countExported(Math.ceil(file.byteLength / 3) * 4);
	return encodeBase64(file);
}
