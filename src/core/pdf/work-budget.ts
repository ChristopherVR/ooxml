/**
 * The work one PDF document may ask of a reader in all. Per-page limits start again on every page,
 * so a small file whose pages share one expensive stream, font or CMap would pay each time; these
 * counters live on the document and every page, form run and font draws on the same account.
 *
 * Each allowance is a fixed base plus a share proportional to the file's size, so a large real
 * document is never refused for being large and a tiny file cannot ask for hours of work.
 */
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
	 * Picture work (decoded sample bytes plus three bytes for each pixel converted) the document's
	 * pages may ask for in all. A page has a budget of its own as well (`PAGE_IMAGE_WORK`).
	 */
	imageLeft: number;
	readonly expansion: ExpansionBudget;

	constructor(fileBytes: number) {
		this.tokensLeft = 2_000_000 + 100 * fileBytes;
		this.bytesLeft = 512 * 1024 * 1024 + 500 * fileBytes;
		this.imageLeft = 8_000_000_000 + 50_000 * fileBytes;
		this.expansion = { left: 2_000_000 + 200 * fileBytes };
	}
}
