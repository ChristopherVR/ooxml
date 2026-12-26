/**
 * The mixed state of the Format pane controls. A number box is empty; of the controls that cannot
 * be, a slider hides its thumb, a colour box is crossed out and a checkbox shows a dash
 * (`HOST_STYLES` draws the first two); a drop-down shows nothing (`office-ui-select`). An empty box
 * is not read out as mixed, so all but the checkbox say it in words too.
 * Fields drawn from descriptors know it from their view (`InspectorFieldView.mixed`); a control a
 * binding draws itself asks {@link isControlMixed} with the selection it formats.
 *
 * @module render/inspector/mixed-control
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, hasTextProperties } from 'ooxml-core/pptx';

import { characterFormatsOf } from '../character-formats';
import { isElementLocked } from '../element-locks';
import { fillColorOf, strokeColorOf, textColorOf } from '../inspector-helpers';
import { watchMixedColorPicks } from '../mixed-color-pick';
import { text3dEmuToPt } from '../text-3d-fields';
import { textFontSizePtToPx } from '../text-format-presets';
import { formatMixedValue } from './format-section-mixed';
import { resolveShapeFillView } from './shape-fill-actions';
import { shapeFillModeOf } from './shape-fill-fields';
import { tableTextStyleOf } from './table-text-style';

type Read = (element: PptxElement) => unknown;

/** `undefined` for an element without shape style: it takes no part. */
const shape =
	(read: (style: ShapeStyle | undefined, element: PptxElement) => unknown): Read =>
	(element) =>
		hasShapeProperties(element) ? read(element.shapeStyle, element) : undefined;
const text =
	(read: (style: TextStyle | undefined) => unknown): Read =>
	(element) =>
		hasTextProperties(element) ? read(element.textStyle) : undefined;
const hex = (color: string | undefined, fallback: string): string =>
	(color ?? fallback).toLowerCase();

/** What each control a binding draws itself shows. */
const CONTROLS = {
	/** The colour of a solid fill; another kind of fill has none in common with it. */
	fillColor: shape((style, element) => {
		const mode = shapeFillModeOf(style);
		return mode === 'solid' ? hex(fillColorOf(element), '') : `:${mode}`;
	}),
	patternForeground: shape((style) => hex(style?.fillColor, '#000000')),
	patternBackground: shape((style) => hex(style?.fillPatternBackgroundColor, '#ffffff')),
	strokeColor: shape((_style, element) => hex(strokeColorOf(element), '')),
	textColor: (element) =>
		element.type === 'table'
			? hex(tableTextStyleOf(element)?.color, '#000000')
			: hasTextProperties(element)
				? hex(textColorOf(element), '')
				: undefined,
	text3d: text((style) => (style?.text3d?.extrusionHeight ?? 0) > 0),
	extrusionColor: text((style) => hex(style?.text3d?.extrusionColor, '#888888')),
	extrusionDepth: text((style) => text3dEmuToPt(style?.text3d?.extrusionHeight)),
	bevelTopType: text((style) => style?.text3d?.bevelTopType ?? 'none'),
	bevelTopWidth: text((style) => text3dEmuToPt(style?.text3d?.bevelTopWidth)),
	bevelTopHeight: text((style) => text3dEmuToPt(style?.text3d?.bevelTopHeight)),
	bevelBottomType: text((style) => style?.text3d?.bevelBottomType ?? 'none'),
	bevelBottomWidth: text((style) => text3dEmuToPt(style?.text3d?.bevelBottomWidth)),
	bevelBottomHeight: text((style) => text3dEmuToPt(style?.text3d?.bevelBottomHeight)),
	textMaterial: text((style) => style?.text3d?.presetMaterial ?? ''),
	opacity: (element) => Math.round((element.opacity ?? 1) * 100),
	flipHorizontal: (element) => Boolean(element.flipHorizontal),
	flipVertical: (element) => Boolean(element.flipVertical),
} satisfies Record<string, Read>;

type ReadCharacters = (style: Partial<TextStyle>) => unknown;

/** The character formats, compared over the runs; table cells have these too. */
const CELL_CHARACTERS = {
	textFont: (style) => style.fontFamily ?? '',
	textSize: (style) => style.fontSize ?? textFontSizePtToPx(18),
	bold: (style) => Boolean(style.bold),
	italic: (style) => Boolean(style.italic),
	underline: (style) => Boolean(style.underline),
	strikethrough: (style) => Boolean(style.strikethrough),
} satisfies Record<string, ReadCharacters>;
const CHARACTERS = {
	highlightColor: (style) => hex(style.highlightColor, ''),
	underlineStyle: (style) => style.underlineStyle || 'sng',
	underlineColor: (style) => hex(style.underlineColor ?? style.color, '#000000'),
	textOutlineColor: (style) => hex(style.textOutlineColor, '#000000'),
	textOutlineWidth: (style) => style.textOutlineWidth ?? 0,
	superscript: (style) => (style.baseline ?? 0) > 0,
	subscript: (style) => (style.baseline ?? 0) < 0,
} satisfies Record<string, ReadCharacters>;

/** The controls of one gradient stop, followed by the index of the stop. */
type StopControl = 'color' | 'position' | 'opacity' | 'brightness';
type StopControlId = `stop:${StopControl}:${number}`;

export type MixedControl =
	| keyof typeof CONTROLS
	| keyof typeof CELL_CHARACTERS
	| keyof typeof CHARACTERS
	| StopControlId;

/** The value of one stop; another kind of fill, and a gradient without the stop, has none. */
function readStop(control: string): Read {
	const [, field, index] = control.split(':');
	return shape((style) => {
		const stop = resolveShapeFillView(style).stops?.[Number(index)];
		return stop ? stop[field as StopControl] : null;
	});
}

function charactersOf(element: PptxElement): Partial<TextStyle>[] {
	const formats = characterFormatsOf(element);
	return element.type === 'table'
		? formats.map(({ fontSize, ...style }) =>
				fontSize === undefined ? style : { ...style, fontSize: textFontSizePtToPx(fontSize) },
			)
		: formats;
}

/**
 * Whether the elements of `selected` that have what `control` shows disagree on it. A locked one,
 * which an edit leaves as it is, does not count: a toggle could never be switched off with it.
 */
export function isControlMixed(selected: readonly PptxElement[], control: MixedControl): boolean {
	const selection = selected.filter((element) => !isElementLocked(element));
	if (selection.length < 2) {
		return false;
	}
	const cells = (CELL_CHARACTERS as Partial<Record<string, ReadCharacters>>)[control];
	const characters = cells ?? (CHARACTERS as Partial<Record<string, ReadCharacters>>)[control];
	if (characters) {
		const texts = cells ? selection : selection.filter(hasTextProperties);
		return new Set(texts.flatMap((element) => charactersOf(element).map(characters))).size > 1;
	}
	const read = (CONTROLS as Partial<Record<string, Read>>)[control] ?? readStop(control);
	const having = selection.filter((element) => read(element) !== undefined);
	return formatMixedValue(having, read).mixed;
}

/** The attributes of a control in the mixed state; none in any other. */
export interface MixedControlAttributes {
	'data-mixed'?: string;
	title?: string;
	'aria-valuetext'?: string;
	'aria-description'?: string;
}

/**
 * `kind` is the field's control; `label` is the translated `pptx.formatPane.mixed`. From the first
 * mixed control on, picks in the page's crossed-out colour boxes are watched: a browser says
 * nothing of a pick of the colour such a box still holds.
 */
export function mixedControlAttributes(
	mixed: boolean,
	kind: 'range' | 'color' | 'number' | 'select',
	label: string,
): MixedControlAttributes {
	if (mixed) {
		watchMixedColorPicks();
	}
	return mixed
		? {
				'data-mixed': '',
				title: label,
				[kind === 'range' ? 'aria-valuetext' : 'aria-description']: label,
			}
		: {};
}

const ATTRIBUTES = ['data-mixed', 'title', 'aria-valuetext', 'aria-description'] as const;

/** {@link mixedControlAttributes} put on `control`, for a binding that draws its controls by hand. */
export function showMixedControl(control: HTMLElement, mixed: boolean, label: string): void {
	const kind = (control as Partial<HTMLInputElement>).type === 'range' ? 'range' : 'select';
	const attributes = mixedControlAttributes(mixed, kind, label);
	for (const name of ATTRIBUTES) {
		const value = attributes[name];
		if (value === undefined) {
			control.removeAttribute(name);
		} else if (control.getAttribute(name) !== value) {
			control.setAttribute(name, value);
		}
	}
}
