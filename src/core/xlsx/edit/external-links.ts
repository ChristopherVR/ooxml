// Data > Edit Links: Change Source, Break Link, Update Values and the Startup Prompt. Each is one
// undo step. The link list lives in `workbook.dataLinks` (replaced, never mutated); Break Link also
// rewrites the formulas and names that read the link, as Excel's `Workbook.BreakLink` does.
import type {
	DataLinks,
	ExternalLink,
	ExternalSheetCache,
	UpdateLinksPrompt,
	Workbook,
} from '../model';
import { externalLinksOf, readExternalLinks, startupPromptOf } from '../links/external-read';
import { afterRemoval, linksReadBy, namesUsedBy, renumberLinks } from '../links/external-refs';
import type { EditContext } from './context';
import type { EditScope } from './history';

export const MAX_LINK_TARGET = 2048;
const UNSAFE_SCHEME = /^\s*(?:javascript|data|vbscript):/i;

export type LinkProblem = 'missing' | 'target-empty' | 'target-too-long' | 'target-unsafe';

const MESSAGES: Record<LinkProblem, string> = {
	missing: 'The link does not exist.',
	'target-empty': 'Enter the file to link to.',
	'target-too-long': 'The address is too long.',
	'target-unsafe': 'That address cannot be used as a link source.',
};

export const linkMessage = (problem: LinkProblem): string => MESSAGES[problem];

export class LinkError extends Error {
	constructor(readonly problem: LinkProblem) {
		super(MESSAGES[problem]);
	}
}

/** Why `target` cannot be a link source, or undefined. */
export function linkTargetProblem(target: string): LinkProblem | undefined {
	const text = target.trim();
	if (!text) return 'target-empty';
	if (text.length > MAX_LINK_TARGET) return 'target-too-long';
	// eslint-disable-next-line no-control-regex
	if (/[\u0000-\u001f]/.test(text) || UNSAFE_SCHEME.test(text)) return 'target-unsafe';
	return undefined;
}

const dataLinksOf = (workbook: Workbook): DataLinks =>
	workbook.dataLinks ?? { externalLinks: readExternalLinks(workbook), removedParts: [] };

function linkAt(workbook: Workbook, index: number): ExternalLink {
	const link = Number.isInteger(index) ? externalLinksOf(workbook)[index] : undefined;
	if (!link) throw new LinkError('missing');
	return link;
}

function replaceLink(workbook: Workbook, index: number, next: ExternalLink): void {
	const current = dataLinksOf(workbook);
	workbook.dataLinks = {
		...current,
		externalLinks: current.externalLinks.map((link, i) => (i === index ? next : link)),
	};
}

/** Change Source: points the link at another workbook. The cached values stay until updated. */
export function changeLinkSource(ctx: EditContext, index: number, target: string): void {
	const link = linkAt(ctx.workbook, index);
	const problem = linkTargetProblem(target);
	if (problem) throw new LinkError(problem);
	const next = target.trim();
	if (next === link.target) return;
	ctx.run('Change link source', 'names', [{ kind: 'meta' }], () => {
		replaceLink(ctx.workbook, index, { ...link, target: next, targetChanged: true });
	});
}

/** Update Values: installs values read from the linked workbook and recalculates dependents. */
export function setLinkValues(
	ctx: EditContext,
	index: number,
	cache: { sheetNames: readonly string[]; sheets: readonly ExternalSheetCache[] },
	now = Date.now(),
): void {
	const link = linkAt(ctx.workbook, index);
	ctx.run(
		'Update links',
		'cells',
		[{ kind: 'meta' }],
		() => {
			replaceLink(ctx.workbook, index, {
				...link,
				sheetNames: cache.sheetNames,
				sheets: cache.sheets,
				cacheChanged: true,
				updatedAt: now,
			});
		},
		{ structural: true },
	);
}

/** The startup prompt (`workbookPr updateLinks`). */
export function setStartupPrompt(ctx: EditContext, prompt: UpdateLinksPrompt): void {
	if (startupPromptOf(ctx.workbook) === prompt) return;
	ctx.run('Startup prompt', 'view', [{ kind: 'meta' }], () => {
		ctx.workbook.dataLinks = { ...dataLinksOf(ctx.workbook), startupPrompt: prompt };
	});
}

/** What Break Link converted. */
export interface BreakLinkResult {
	/** Formula cells replaced by their values. */
	formulas: number;
	/** Defined names that read the link and now refer to `#REF!`. */
	names: number;
}

/** Defined names (lower case) that read link `book` directly or through another name. */
function namesReaching(workbook: Workbook, book: number): Set<string> {
	const reaching = new Set<string>();
	for (let grew = true; grew;) {
		grew = false;
		for (const name of workbook.definedNames) {
			const key = name.name.toLowerCase();
			if (reaching.has(key)) continue;
			if (
				linksReadBy(name.formula).includes(book) ||
				namesUsedBy(name.formula).some((used) => reaching.has(used))
			) {
				reaching.add(key);
				grew = true;
			}
		}
	}
	return reaching;
}

/** Whether any formula of the sheet reads a link, or a name that reaches one. */
function sheetTouched(workbook: Workbook, sheet: number, reaching: ReadonlySet<string>): boolean {
	for (const row of workbook.sheets[sheet]?.rows.values() ?? [])
		for (const cell of row.values()) {
			const formula = cell.formula;
			if (formula === undefined) continue;
			if (formula.includes('[') || namesUsedBy(formula).some((used) => reaching.has(used)))
				return true;
		}
	return false;
}

/**
 * Break Link: replaces every formula that reads the link (directly or through a name) with its
 * cached value, points the names that read it at `#REF!`, renumbers the links after it and
 * removes the link. Charts and other parts that still read the link keep their cached data.
 */
export function breakLink(ctx: EditContext, index: number): BreakLinkResult {
	const { workbook } = ctx;
	const link = linkAt(workbook, index);
	const book = index + 1;
	const reaching = namesReaching(workbook, book);
	const result: BreakLinkResult = { formulas: 0, names: 0 };
	const scopes: EditScope[] = [{ kind: 'meta' }];
	workbook.sheets.forEach((_, sheet) => {
		if (sheetTouched(workbook, sheet, reaching)) scopes.push({ kind: 'sheet', sheet });
	});
	const renumber = afterRemoval(book);
	ctx.run(
		'Break link',
		'cells',
		scopes,
		() => {
			for (const sheet of workbook.sheets)
				for (const row of sheet.rows.values())
					for (const cell of row.values()) {
						const formula = cell.formula;
						if (formula === undefined) continue;
						const reads =
							linksReadBy(formula).includes(book) ||
							namesUsedBy(formula).some((used) => reaching.has(used));
						if (reads) {
							delete cell.formula;
							delete cell.arrayRange;
							delete cell.legacyFormula;
							delete cell.dynamicArray;
							result.formulas++;
						} else {
							const next = renumberLinks(formula, renumber);
							if (next !== formula) cell.formula = next;
						}
					}
			for (const name of workbook.definedNames) {
				if (linksReadBy(name.formula).includes(book) || reaching.has(name.name.toLowerCase())) {
					if (name.formula !== '#REF!') result.names++;
					name.formula = '#REF!';
				} else name.formula = renumberLinks(name.formula, renumber);
			}
			const current = dataLinksOf(workbook);
			workbook.dataLinks = {
				...current,
				externalLinks: current.externalLinks.filter((_, i) => i !== index),
				removedParts: link.part ? [...current.removedParts, link.part] : current.removedParts,
			};
		},
		{ structural: true },
	);
	return result;
}
