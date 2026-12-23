/**
 * The work one PDF document may ask of a reader in all. Per-page limits start again on every page,
 * so a small file whose pages share one expensive stream, font or CMap would pay each time; these
 * counters live on the document and every page, form run and font draws on the same account.
 *
 * Each allowance is a fixed base plus a share proportional to the file's size, so a large real
 * document is never refused for being large and a tiny file cannot ask for hours of work.
 */
import type { PdfPageImage } from './page-content';

/** Most decoded picture bytes one document keeps for pages that draw the same image. */
const IMAGE_CACHE_BYTES = 128 * 1024 * 1024;

export interface ExpansionBudget {
	/** Table entries (CMap codes and CID widths) the document may still expand ranges into. */
	left: number;
}

export class PdfWork {
	/** Content tokens the document's pages may read in all. */
	tokensLeft: number;
	/** Content bytes (page streams and every form run) the document's pages may scan in all. */
	bytesLeft: number;
	/**
	 * Picture work (decoded sample bytes plus a few bytes for each pixel converted and encoded) the document's
	 * pages may ask for in all. A page has a budget of its own as well (`PAGE_IMAGE_WORK`).
	 */
	imageLeft: number;
	/**
	 * JPEG bytes the document's pages may hold in all. A JPEG passes through as it is, so a small
	 * Flate stream that inflates to tens of megabytes would otherwise stay in every page's list.
	 */
	jpegBytesLeft: number;
	/**
	 * Bytes of the distinct pictures the document's pages keep. A picture drawn again shares the
	 * bytes of its first draw (and the Word import writes one media part for it), so only the first
	 * draw is charged.
	 */
	keptBytesLeft: number;
	readonly expansion: ExpansionBudget;
	/** Work on cutting shapes by clipping paths (`geometry/polygon-region.ts`), about one unit an edge. */
	readonly clip: { left: number };
	/** Pictures already decoded, by their stream, so pages sharing an image decode it once. */
	readonly images = new Map<object, PdfPageImage>();
	#imageBytes = 0;

	constructor(fileBytes: number) {
		this.tokensLeft = 2_000_000 + 100 * fileBytes;
		this.bytesLeft = 512 * 1024 * 1024 + 500 * fileBytes;
		this.imageLeft = 500_000_000 + 1_000 * fileBytes;
		this.keptBytesLeft = 1024 * 1024 * 1024 + 64 * fileBytes;
		this.jpegBytesLeft = 256 * 1024 * 1024 + 8 * fileBytes;
		this.clip = { left: 40_000_000 + 200 * fileBytes };
		this.expansion = { left: 2_000_000 + 200 * fileBytes };
	}

	/** Keeps a decoded picture for the next page that draws the same stream, within a byte limit. */
	keepImage(key: object, image: PdfPageImage): void {
		// A refusal may only mean this page's budget ran out, so only pictures are kept.
		if (image.format === 'unsupported') return;
		const size = image.data?.length ?? 0;
		if (this.#imageBytes + size > IMAGE_CACHE_BYTES) return;
		this.#imageBytes += size;
		this.images.set(key, image);
	}
}
