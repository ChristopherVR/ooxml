/**
 * The mixed state of the Format pane controls that cannot be left empty: a slider hides its thumb,
 * a colour box is crossed out and a checkbox shows a dash (`HOST_STYLES` draws the first two).
 * Fields drawn from descriptors know it from their view (`InspectorFieldView.mixed`); a control a
 * binding draws itself asks {@link isControlMixed} with the selection it formats.
 *
 * @module render/inspector/mixed-control
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, hasTextProperties } from 'ooxml-core/pptx';

import { fillColorOf, strokeColorOf, textColorOf } from '../inspector-helpers';
import { formatMixedValue } from './format-section-mixed';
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
	highlightColor: text((style) => hex(style?.highlightColor, '')),
	underlineColor: text((style) => hex(style?.underlineColor ?? style?.color, '#000000')),
	textOutlineColor: text((style) => hex(style?.textOutlineColor, '#000000')),
	strikethrough: text((style) => Boolean(style?.strikethrough)),
	superscript: text((style) => (style?.baseline ?? 0) > 0),
	subscript: text((style) => (style?.baseline ?? 0) < 0),
	text3d: text((style) => (style?.text3d?.extrusionHeight ?? 0) > 0),
	extrusionColor: text((style) => hex(style?.text3d?.extrusionColor, '#888888')),
	opacity: (element) => Math.round((element.opacity ?? 1) * 100),
	flipHorizontal: (element) => Boolean(element.flipHorizontal),
	flipVertical: (element) => Boolean(element.flipVertical),
} satisfies Record<string, Read>;

export type MixedControl = keyof typeof CONTROLS;

/** Whether the elements of `selection` that have what `control` shows disagree on it. */
export function isControlMixed(selection: readonly PptxElement[], control: MixedControl): boolean {
	if (selection.length < 2) {
		return false;
	}
	const read: Read = CONTROLS[control];
	const having = selection.filter((element) => read(element) !== undefined);
	return formatMixedValue(having, read).mixed;
}

/** The attributes of a slider or colour box in the mixed state; none in any other. */
export interface MixedControlAttributes {
	'data-mixed'?: string;
	title?: string;
	'aria-valuetext'?: string;
	'aria-description'?: string;
}

/** `label` is the translated `pptx.formatPane.mixed`. */
export function mixedControlAttributes(
	mixed: boolean,
	kind: 'range' | 'color',
	label: string,
): MixedControlAttributes {
	return mixed
		? {
				'data-mixed': '',
				title: label,
				[kind === 'range' ? 'aria-valuetext' : 'aria-description']: label,
			}
		: {};
}

const ATTRIBUTES = ['data-mixed', 'title', 'aria-valuetext', 'aria-description'] as const;

/** {@link mixedControlAttributes} put on `input`, for a binding that draws its controls by hand. */
export function showMixedControl(input: HTMLInputElement, mixed: boolean, label: string): void {
	const attributes = mixedControlAttributes(
		mixed,
		input.type === 'range' ? 'range' : 'color',
		label,
	);
	for (const name of ATTRIBUTES) {
		const value = attributes[name];
		if (value === undefined) {
			input.removeAttribute(name);
		} else {
			input.setAttribute(name, value);
		}
	}
}
