// Where the links read from a loaded package are kept, so the calculation engine can answer an
// external reference (`[1]Sheet1!A1`) from the cached values without importing the package reader.
import type { ExternalLink, Workbook } from '../model';

const derived = new WeakMap<object, readonly ExternalLink[]>();

/** Remembers the links read from a package's parts. */
export const rememberLinks = (parts: object, links: readonly ExternalLink[]): void => {
	derived.set(parts, links);
};

/** The links read from the package's parts, when the reader has run. */
export const rememberedLinks = (parts: object): readonly ExternalLink[] | undefined =>
	derived.get(parts);

/** The links as they stand: edited ones, else those the loader read (none for a new workbook). */
export const loadedLinksOf = (workbook: Workbook): readonly ExternalLink[] =>
	workbook.dataLinks?.externalLinks ??
	(workbook.source ? derived.get(workbook.source.parts) : undefined) ??
	[];
