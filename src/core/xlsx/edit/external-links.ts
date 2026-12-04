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
import { externalLinksOf } from '../links/external-eval';
import { startupPromptOf } from '../links/external-read';
import { isSpilledCell } from '../formula/spill';
import {
	afterRemoval,
	carriedPartsReading,
	linksReadBy,
	namesUsedBy,
	renumberLinks,
} from '../links/external-refs';
import type { EditContext } from './context';
import type { EditScope } from './history';

export const MAX_LINK_TARGET = 2048;
const UNSAFE_SCHEME = /^\s*(?:javascript|data|vbscript):/i;

export type LinkProblem =
	| 'missing'
	| 'target-empty'
	| 'target-too-long'
	| 'target-unsafe'
	| 'carried-refs';

const MESSAGES: Record<LinkProblem, string> = {
	missing: 'The link does not exist.',
	'target-empty': 'Enter the file to link to.',
	'target-too-long': 'The address is too long.',
	'target-unsafe': 'That address cannot be used as a link source.',
	'carried-refs':
		'A chart or table in this workbook reads this link or a later one, so the link cannot be broken here.',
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
	workbook.dataLinks ?? { externalLinks: [...externalLinksOf(workbook)], removedParts: [] };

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

const scopeKey = (name: string, localSheet: number | undefined): string =>
	`${localSheet ?? ''}:${name.toLowerCase()}`;

/** Whether a formula on `sheet` (undefined: workbook level) uses a name in `reaching`. */
function usesReaching(
	formula: string,
	sheet: number | undefined,
	reaching: ReadonlySet<string>,
): boolean {
	return namesUsedBy(formula).some(
		(used) => reaching.has(scopeKey(used, sheet)) || reaching.has(scopeKey(used, undefined)),
	);
}

/** Defined names (scope and lower case name) that read link `book` directly or through a name. */
function namesReaching(workbook: Workbook, book: number): Set<string> {
	const reaching = new Set<string>();
	for (let grew = true; grew;) {
		grew = false;
		for (const name of workbook.definedNames) {
			const key = scopeKey(name.name, name.localSheet);
			if (reaching.has(key)) continue;
			if (
				linksReadBy(name.formula).includes(book) ||
				usesReaching(name.formula, name.localSheet, reaching)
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
			if (formula.includes('[') || usesReaching(formula, sheet, reaching)) return true;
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
	if (carriedPartsReading(workbook, book).length) throw new LinkError('carried-refs');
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
			workbook.sheets.forEach((sheet, sheetIndex) => {
				for (const row of sheet.rows.values())
					for (const cell of row.values()) {
						const formula = cell.formula;
						if (formula === undefined) continue;
						const reads =
							linksReadBy(formula).includes(book) || usesReaching(formula, sheetIndex, reaching);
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
				// Values a converted spill formula wrote stay as plain values.
				for (const row of sheet.rows.values())
					for (const cell of row.values()) {
						if (!isSpilledCell(cell)) continue;
						const anchor = sheet.rows.get(cell.spillAnchor.row)?.get(cell.spillAnchor.col);
						if (!anchor || anchor.formula === undefined)
							delete (cell as { spillAnchor?: unknown }).spillAnchor;
					}
			});
			for (const name of workbook.definedNames) {
				if (
					linksReadBy(name.formula).includes(book) ||
					reaching.has(scopeKey(name.name, name.localSheet))
				) {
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
