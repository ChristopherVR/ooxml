import {
	effectiveTextScalePercent,
	resolveRunFormatting,
	isLigatures,
	LIGATURE_VALUES,
	type Ligatures,
	type RunFormatting,
	type ThemeColorReference,
} from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	applyRunFormattingPatch,
	CHARACTER_BORDER,
	characterBorderShown,
	type RunFormattingPatch,
} from 'ooxml-core/docx/ui';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { effectiveFont } from './font-sync';
import { applyVerticalAlign } from './inline-commands';
import { applyFont, applyFontColor } from './ribbon-commands';
import { runOf, styleModelOf } from './run-styles';
import { schema } from './schema';
import { toggleFormat, type ToggleKey } from './toggle-commands';
import { batchFontFormat } from './font-format-batch';
import { signedTwips, halfPointsFromPoints } from 'ooxml-core/docx';

/** The ligature choices, labelled as the Font dialog and the Text Effects dialog show them. */
export const LIGATURE_OPTIONS: ReadonlyArray<readonly [string, string]> = LIGATURE_VALUES.map(
	(value) => [
		value,
		value === 'none'
			? 'None'
			: value === 'all'
				? 'All'
				: value.replace(/([A-Z])/g, ' $1').replace(/^./, (letter) => letter.toUpperCase()),
	],
);

export type UnderlineKind = 'none' | 'single' | 'double' | 'dotted' | 'dash' | 'wave';
export type Script = 'none' | 'superscript' | 'subscript';

/** Formatting edited by the Font dialog, in UI units (points instead of twips). */
export interface FontFormat {
	family: string;
	size: number;
	color: string;
	bold: boolean;
	italic: boolean;
	underline: UnderlineKind;
	/** `null` is Word's "Automatic" (the text colour). */
	underlineColor: string | null;
	strike: boolean;
	doubleStrike: boolean;
	script: Script;
	smallCaps: boolean;
	caps: boolean;
	hidden: boolean;
	/** Expanded (positive) or condensed (negative) character spacing in points. */
	spacing: number;
	scale: number;
	/** Baseline displacement in points; positive raises, negative lowers. */
	position: number;
	/** Minimum point size for kerning; zero means off. */
	kerning: number;
	ligatures: Ligatures;
}

/** Changes the Font dialog applies: format fields, and the theme references of picked colours. */
export type FontFormatChanges = Partial<FontFormat> & {
	/** Theme Colors pick of `color` (`w:color/@w:themeColor`). */
	colorTheme?: ThemeColorReference | undefined;
	/** Theme Colors pick of `underlineColor` (`w:u/@w:themeColor`). */
	underlineColorTheme?: ThemeColorReference | undefined;
};

/** A selection's format, with `null` for a field whose value differs across the selection. */
export type FontFormatState = { [K in keyof FontFormat]: FontFormat[K] | null };

const FIELDS = [
	'family',
	'size',
	'color',
	'bold',
	'italic',
	'underline',
	'underlineColor',
	'strike',
	'doubleStrike',
	'script',
	'smallCaps',
	'caps',
	'hidden',
	'spacing',
	'scale',
	'position',
	'kerning',
	'ligatures',
] as const satisfies readonly (keyof FontFormat)[];

function underlineKind(resolved: RunFormatting): UnderlineKind {
	if (!resolved.underline) return 'none';
	const style = resolved.underlineStyle ?? '';
	if (/double/i.test(style)) return 'double';
	if (/dot/i.test(style)) return 'dotted';
	if (/dash/i.test(style)) return 'dash';
	if (/wav/i.test(style)) return 'wave';
	return 'single';
}

/** A run's formatting after its character and paragraph styles. */
export function resolvedOf(
	state: EditorState,
	text: ProseMirrorNode,
	paragraph: ProseMirrorNode,
	/** Direct properties to leave out: what the run would have without them. */
	without: readonly (keyof RunFormatting)[] = [],
): RunFormatting {
	const model = styleModelOf(state);
	const run = runOf(text);
	if (run) for (const key of without) delete run[key];
	return run && model
		? resolveRunFormatting(run, {
				runCatalog: model.characterStyles,
				paragraphCatalog: model.paragraphStyles,
				paragraphStyleId: paragraph.attrs.style || undefined,
			})
		: (run ?? {});
}

function formatOf(
	state: EditorState,
	text: ProseMirrorNode,
	paragraph: ProseMirrorNode,
	pos: number,
): FontFormat {
	const resolved = resolvedOf(state, text, paragraph);
	const { family, size } = effectiveFont(state, text, paragraph, pos);
	return {
		family,
		size,
		color: resolved.color && /^#[0-9a-f]{6}$/i.test(resolved.color) ? resolved.color : '#000000',
		bold: Boolean(resolved.bold),
		italic: Boolean(resolved.italic),
		underline: underlineKind(resolved),
		underlineColor:
			resolved.underlineColor && /^#[0-9a-f]{6}$/i.test(resolved.underlineColor)
				? resolved.underlineColor
				: null,
		strike: Boolean(resolved.strike),
		doubleStrike: Boolean(resolved.doubleStrike),
		script:
			resolved.verticalAlign === 'superscript' || resolved.verticalAlign === 'subscript'
				? resolved.verticalAlign
				: 'none',
		smallCaps: Boolean(resolved.smallCaps),
		caps: Boolean(resolved.caps),
		hidden: Boolean(resolved.vanish),
		spacing: (resolved.characterSpacingTwips ?? 0) / 20,
		scale: effectiveTextScalePercent(resolved.textScalePercent),
		position: (resolved.positionHalfPoints ?? 0) / 2,
		kerning: (resolved.kerningHalfPoints ?? 0) / 2,
		ligatures: resolved.ligatures ?? 'none',
	};
}

export interface Piece {
	node: ProseMirrorNode;
	parent: ProseMirrorNode;
	pos: number;
}

/** Each text piece the selection covers (the caret's own when collapsed). */
export function piecesOf(state: EditorState, selection = state.selection): Piece[] {
	const { doc } = state;
	const pieces: Piece[] = [];
	const { $from } = selection;
	if (selection.empty) {
		const marks =
			selection === state.selection ? (state.storedMarks ?? $from.marks()) : $from.marks();
		return [{ node: schema.text('x', marks), parent: $from.parent, pos: $from.pos }];
	}
	for (const { $from: start, $to } of selection.ranges)
		doc.nodesBetween(start.pos, $to.pos, (node, pos, parent) => {
			if (node.isInline && node.type.name !== 'equation' && parent)
				pieces.push({ node, parent, pos });
		});
	if (!pieces.length)
		pieces.push({ node: schema.text('x', $from.marks()), parent: $from.parent, pos: $from.pos });
	return pieces;
}

/** The format of each text piece the selection covers (the caret's own when collapsed). */
function formatsOf(state: EditorState, selection = state.selection): FontFormat[] {
	return piecesOf(state, selection).map(({ node, parent, pos }) =>
		formatOf(state, node, parent, pos),
	);
}

/** The selection's font format (or the caret's), with `null` where the selection mixes values. */
export function readFontFormat(state: EditorState, selection = state.selection): FontFormatState {
	const formats = formatsOf(state, selection);
	const result = {} as Record<string, unknown>;
	for (const field of FIELDS) {
		const first = formats[0]?.[field];
		result[field] = formats.every((format) => format[field] === first) ? first : null;
	}
	return result as FontFormatState;
}

/** Whether every piece shows `key` (true), none does (false), or the selection is mixed (null). */
function shows(state: EditorState, key: ToggleKey): boolean | null {
	const values = formatsOf(state).map((format) =>
		key === 'underline' ? format.underline !== 'none' : format[key],
	);
	if (values.every(Boolean)) return true;
	return values.some(Boolean) ? null : false;
}

/** Drives Word's toggle command until the selection shows `desired`, handling mixed selections. */
function setToggle(view: EditorView, key: ToggleKey, desired: boolean): void {
	for (let attempt = 0; attempt < 2; attempt++) {
		if (shows(view.state, key) === desired) return;
		toggleFormat(key)(view.state, view.dispatch, view);
	}
}

type ExtraPatch = RunFormattingPatch;

/** Applies a property patch through the shared text and inline-object command. */
export function patchExtraProps(
	view: EditorView,
	patch: Parameters<typeof applyRunFormattingPatch>[0],
): void {
	applyRunFormattingPatch(patch)(view.state, view.dispatch, view);
}

/** Applies the fields present in `changes` to the selection; untouched fields keep their values. */
export function applyFontFormat(view: EditorView, changes: FontFormatChanges): void {
	if (!view.editable) return;
	batchFontFormat(view, (draft) => applyFontFields(draft, changes));
}

function applyFontFields(view: EditorView, changes: FontFormatChanges): void {
	if (changes.family !== undefined) applyFont(view, 'family', changes.family);
	if (changes.size !== undefined) applyFont(view, 'size', String(changes.size));
	if (changes.color !== undefined) {
		if (changes.colorTheme) applyFontColor(view, changes.color, changes.colorTheme);
		else applyFont(view, 'color', changes.color);
	}
	if (changes.bold !== undefined) setToggle(view, 'bold', changes.bold);
	if (changes.italic !== undefined) setToggle(view, 'italic', changes.italic);
	if (changes.strike !== undefined) setToggle(view, 'strike', changes.strike);
	if (changes.underline !== undefined) {
		setToggle(view, 'underline', changes.underline !== 'none');
		patchExtraProps(view, {
			underlineStyle:
				changes.underline === 'none' || changes.underline === 'single'
					? undefined
					: changes.underline,
		});
	}
	if (changes.script !== undefined) {
		const current = readFontFormat(view.state).script;
		if (current !== changes.script) {
			applyVerticalAlign(view, changes.script === 'none' ? 'baseline' : changes.script);
		}
	}
	const extras: ExtraPatch = {};
	if (isLigatures(changes.ligatures)) extras.ligatures = changes.ligatures;
	if (changes.underlineColor !== undefined) {
		extras.underlineColor = changes.underlineColor ?? undefined;
		// A new underline colour replaces the theme colour the old one had.
		extras.underlineColorTheme = changes.underlineColor ? changes.underlineColorTheme : undefined;
	}
	if (changes.doubleStrike !== undefined) extras.doubleStrike = changes.doubleStrike;
	if (changes.smallCaps !== undefined) extras.smallCaps = changes.smallCaps;
	if (changes.caps !== undefined) extras.caps = changes.caps;
	if (changes.hidden !== undefined) extras.vanish = changes.hidden;
	if (changes.spacing !== undefined && Number.isFinite(changes.spacing))
		extras.characterSpacingTwips = signedTwips(Math.round(changes.spacing * 20));
	if (
		changes.scale !== undefined &&
		Number.isInteger(changes.scale) &&
		changes.scale >= 0 &&
		changes.scale <= 600
	)
		extras.textScalePercent = changes.scale;
	if (changes.position !== undefined && Number.isFinite(changes.position))
		extras.positionHalfPoints = halfPointsFromPoints(changes.position);
	if (changes.kerning !== undefined && Number.isFinite(changes.kerning) && changes.kerning >= 0)
		extras.kerningHalfPoints = halfPointsFromPoints(changes.kerning);
	if (Object.keys(extras).length) patchExtraProps(view, extras);
}

/** Whether every piece of the selection shows a character border (true), none does (false), or
 * the selection is mixed (null). */
export function characterBorderState(state: EditorState): boolean | null {
	const shown = piecesOf(state).map(({ node, parent }) =>
		characterBorderShown(resolvedOf(state, node, parent).textBorder),
	);
	if (shown.every(Boolean)) return true;
	return shown.some(Boolean) ? null : false;
}

/**
 * Word's Home > Character Border: boxes the selection in a single half-point line, or removes the
 * box when the whole selection already has one. A border a style gives is switched off with
 * `w:val="none"`.
 */
export function toggleCharacterBorder(view: EditorView): void {
	if (!view.editable) return;
	batchFontFormat(view, (draft) => {
		if (characterBorderState(draft.state) !== true) {
			patchExtraProps(draft, { textBorder: { ...CHARACTER_BORDER } });
			return;
		}
		patchExtraProps(draft, { textBorder: undefined });
		if (characterBorderState(draft.state) !== false)
			patchExtraProps(draft, { textBorder: { style: 'none' } });
	});
}
