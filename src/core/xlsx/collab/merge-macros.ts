// The macros and the custom ribbon of a workbook merge. They are one unit, which never mixes two
// versions, and a project belongs to the sheets that it has a module for.
import type { MergeOverlapStep } from '../../text/merge-overlap';
import type { MergeContext } from './merge-bundles';
import { sheetName } from './merge-entries';
import { whole } from './merge-needs';

const PROJECT = 'book/macros';
export const MACRO_KEYS: readonly string[] = [PROJECT, 'book/ribbon'];
export const isMacroKey = (key: string): boolean => MACRO_KEYS.includes(key);

/** The sheets that one version added, removed or gave another module. */
function rebound({ versions, sheetIds }: MergeContext): string[] {
	return sheetIds.filter((id) => {
		const modules = versions.map(({ sheets }) => {
			const state = sheets.get(id);
			return state && (state.sheet.codeName?.toLowerCase() ?? '');
		});
		return new Set(modules).size > 1;
	});
}

/**
 * What has to come from one version with the macros: all of them where the versions conflict, and
 * the sheets whose modules differ where the project does.
 */
export function macroClaim(
	context: MergeContext,
): { keys: string[]; place: MergeOverlapStep[]; issue: string } | undefined {
	const { changes, versions, macros } = context;
	const isOpen = (key: string) => changes.has(key) && changes.get(key) !== 'same';
	const keys = MACRO_KEYS.filter(isOpen);
	const sheets = isOpen(PROJECT) ? rebound(context) : [];
	if (!keys.length || (!macros && !sheets.length)) return undefined;
	if (sheets.length && isOpen('book/codeName')) keys.push('book/codeName');
	return {
		keys: [...keys, ...sheets.map(whole)],
		place: [
			macros?.place[0] ?? { kind: 'macros' },
			...sheets.map((id) => ({ kind: 'sheet' as const, name: sheetName(versions, id) })),
		],
		issue: 'Both versions changed the macros, the custom ribbon or the sheets they belong to.',
	};
}

/** The version whose project the merge took: the one both started from if it still is that one. */
export const projectVersion = (
	{ versions }: MergeContext,
	merged: ReadonlyMap<string, unknown>,
): number =>
	Math.max(
		0,
		versions.findIndex(({ entries }) => entries.get(PROJECT) === merged.get(PROJECT)),
	);
