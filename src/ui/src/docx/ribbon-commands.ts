import type { DocumentModel, ThemeColorReference } from 'ooxml-core/docx';
import { dispatchTableEdit, keepParagraphAfter } from './table-edit-transaction';
import { Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { DEFAULT_TABLE_BORDERS } from 'ooxml-core/docx';
import { cssFontStack } from 'ooxml-core/docx/layout';
import { themeFontOf } from './run-styles';
import { schema } from './schema';
import { parseLineSpacingValue } from 'ooxml-core/docx';
import { twipsAttr } from 'ooxml-core/docx';
import {
	applyRunFormattingPatch,
	clearDirectRunFormatting,
	DEFAULT_TABLE_LOOK,
	displayedPageColor,
} from 'ooxml-core/docx/ui';
import { selectedParagraphs } from './selected-nodes';

export function applyFont(view: EditorView, key: 'family' | 'size' | 'color', value: string) {
	const patch =
		key === 'family'
			? { fontFamily: value }
			: key === 'size'
				? { fontSize: Number(value) }
				: { color: value, colorTheme: undefined };
	applyRunFormattingPatch(patch)(view.state, view.dispatch, view);
}

/**
 * Font Color: a Theme Colors pick stores its theme reference with the colour (`w:themeColor`,
 * tint or shade, and the colour as `w:val`); any other colour replaces a theme reference.
 */
export function applyFontColor(view: EditorView, value: string, theme?: ThemeColorReference) {
	applyRunFormattingPatch({ color: value, colorTheme: theme })(view.state, view.dispatch, view);
}

/** Underline Color, as Font Color: `'automatic'` follows the text colour. */
export function applyUnderlineColor(view: EditorView, value: string, theme?: ThemeColorReference) {
	const color = /^#[0-9a-f]{6}$/i.test(value) ? value.toUpperCase() : undefined;
	applyRunFormattingPatch({
		underlineColor: color,
		underlineColorTheme: color ? theme : undefined,
	})(view.state, view.dispatch, view);
}

export function clearFormatting(view: EditorView) {
	clearDirectRunFormatting(view.state, view.dispatch, view);
}

let tableId = 0;
export const MAX_TABLE_ROWS = 100;
export const MAX_TABLE_COLUMNS = 20;
const clampSize = (value: number | undefined, max: number) =>
	Number.isFinite(value) ? Math.min(max, Math.max(1, Math.floor(value as number))) : 2;

/** Inserts a table of `size` (2 x 2 when unspecified, at most 100 rows and 20 columns). */
export function insertTable(
	view: EditorView,
	idGenerator?: (kind: string) => string,
	size: { rows?: number; columns?: number } = {},
) {
	const rowCount = clampSize(size.rows, MAX_TABLE_ROWS);
	const columnCount = clampSize(size.columns, MAX_TABLE_COLUMNS);
	const ids = new Set<string>();
	view.state.doc.descendants((node) => {
		if (typeof node.attrs.id === 'string' && node.attrs.id) ids.add(node.attrs.id);
	});
	const nextId = (kind: string) => {
		let candidate = '';
		do candidate = idGenerator ? idGenerator(kind) : `dve-${kind}-${++tableId}`;
		while (ids.has(candidate));
		ids.add(candidate);
		return candidate;
	};
	const paragraph = () => schema.nodes.paragraph.create({ id: nextId('cell') });
	const table = schema.nodes.table.create(
		{
			id: nextId('table'),
			borders: JSON.stringify(DEFAULT_TABLE_BORDERS),
			starterGrid: true,
			tablePropertiesKnown: true,
			cellSpacing: 'none',
			tableLook: DEFAULT_TABLE_LOOK,
		},
		Array.from({ length: rowCount }, () =>
			schema.nodes.tableRow.create(
				null,
				Array.from({ length: columnCount }, () => schema.nodes.tableCell.create(null, paragraph())),
			),
		),
	);
	const { tr, selection } = view.state;
	const { $from, empty } = selection;
	const index = $from.index(-1);
	// As in Word, an empty paragraph stays, below the table.
	if (
		empty &&
		$from.parent.isTextblock &&
		!$from.parent.content.size &&
		$from.node(-1).canReplaceWith(index, index, table.type)
	)
		tr.insert($from.before(), table);
	else tr.replaceSelectionWith(table);
	let tablePos: number | undefined;
	tr.doc.descendants((node, pos) => {
		if (node.type === table.type && node.attrs.id === table.attrs.id) tablePos = pos;
		return tablePos === undefined;
	});
	if (tablePos !== undefined) {
		keepParagraphAfter(tr, tablePos, table, nextId('cell'));
		tr.setSelection(Selection.near(tr.doc.resolve(tablePos + 1), 1));
	}
	dispatchTableEdit(view, tr.scrollIntoView());
}

export function updateParagraphs(
	view: EditorView,
	key: 'indent' | 'spacingBefore' | 'spacingAfter' | 'lineSpacing',
	value: string,
) {
	const { state } = view;
	if (key === 'lineSpacing') {
		if (value !== 'inherit' && !parseLineSpacingValue(value)) return;
	} else if (
		key !== 'indent' &&
		value !== 'inherit' &&
		(!Number.isFinite(Number(value)) || Number(value) < 0)
	)
		return;
	const positions = selectedParagraphs(state);
	let transaction = state.tr;
	for (const pos of positions) {
		const node = transaction.doc.nodeAt(pos);
		if (!node) continue;
		if (key === 'indent') {
			const logical = node.attrs.indentStartTwips != null;
			const attr = logical ? 'indentStartTwips' : 'indentLeftTwips';
			const current = Number(node.attrs[attr] ?? 0);
			const next = Math.max(0, current + (value === 'increase' ? 360 : -360));
			transaction = transaction.setNodeMarkup(pos, undefined, {
				...node.attrs,
				[attr]: next,
			});
		} else if (key === 'spacingAfter') {
			transaction = transaction.setNodeMarkup(pos, undefined, {
				...node.attrs,
				spacingAfterTwips: value === 'inherit' ? null : (twipsAttr(Number(value)) ?? null),
			});
		} else if (key === 'spacingBefore') {
			transaction = transaction.setNodeMarkup(pos, undefined, {
				...node.attrs,
				spacingBeforeTwips: value === 'inherit' ? null : (twipsAttr(Number(value)) ?? null),
			});
		} else {
			const lineSpacing = value === 'inherit' ? null : parseLineSpacingValue(value);
			transaction = transaction.setNodeMarkup(pos, undefined, {
				...node.attrs,
				lineSpacingTwips: lineSpacing?.twips ?? null,
				lineSpacingRule: lineSpacing?.rule ?? null,
			});
		}
	}
	if (transaction.docChanged) view.dispatch(closeHistory(transaction).scrollIntoView());
}

export function applyPageStyles(paper: HTMLElement, model: DocumentModel, zoom: number) {
	const page = model.page;
	const defaults = model.characterStyles?.docDefaults;
	const family = defaults && (themeFontOf(defaults, model.theme) ?? defaults.fontFamily);
	paper.style.fontFamily = family
		? cssFontStack(family, model.fontFallbacks?.get(family.toLowerCase()))
		: '';
	paper.style.width = `${page.width}px`;
	paper.style.minHeight = `${page.height}px`;
	paper.style.padding = `${page.marginTop}px ${page.marginRight}px ${page.marginBottom}px ${page.marginLeft}px`;
	// Floating pictures on the editing surface are placed against the page and its margins.
	for (const [name, value] of [
		['--dve-page-width', page.width],
		['--dve-margin-left', page.marginLeft],
		['--dve-margin-right', page.marginRight],
		['--dve-margin-top', page.marginTop],
		['--dve-margin-bottom', page.marginBottom],
		['--dve-page-height', page.height],
	] as const)
		paper.style.setProperty(name, `${value}px`);
	paper.style.transform = 'none';
	paper.style.setProperty('--dve-zoom', String(zoom));
	// Print Layout's pages sit beside the paper in the canvas, so they read the zoom from there.
	paper.parentElement?.style.setProperty('--dve-zoom', String(zoom));
	const pageColor = displayedPageColor(model);
	if (pageColor) paper.style.setProperty('--dve-page-color', `#${pageColor}`);
	else paper.style.removeProperty('--dve-page-color');
	// The browser hyphenates by the text's language; Print Layout's line breaker does not hyphenate.
	paper.style.hyphens = model.autoHyphenation ? 'auto' : '';
}
