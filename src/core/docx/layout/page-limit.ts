/** The document has more pages than the caller lets the layout make (`maxPages`). */
export class DocxPageLimitError extends Error {
	readonly code = 'page-limit';
	constructor(readonly maxPages: number) {
		super(`The document has more than ${maxPages} pages (maxPages).`);
		this.name = 'DocxPageLimitError';
	}
}
