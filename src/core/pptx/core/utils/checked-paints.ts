/**
 * checked-paints.ts: the colours and gradients of a model that others can write (a shared document,
 * a model a host passes in), held to what CSS and SVG may take as a paint.
 */
import { cssPaint } from '../../../color/css-paint';
import { withoutPaletteIndex } from '../../../color/vml-color';
import { checkedValues } from './checked-values';

const PAINT_FIELD =
	/(?:colou?rs?|gradient|gradient(?:fill)?css|background|foreground|^fill|^stroke)$/iu;

/** Whether the name of a model field says that it holds a colour or a gradient. */
export const isPaintField = (field: string): boolean => PAINT_FIELD.test(field);

/** `text` when it is a paint. Older versions kept the palette index VML writes behind a colour. */
export const paintFieldText = (text: string): string | undefined =>
	text === '' ? text : (cssPaint(text) ?? cssPaint(withoutPaletteIndex(text)));

/** `model` without the paints that are none, or `model` itself when all of them are. */
export const withCheckedPaints = <T extends object>(model: T): T =>
	checkedValues(model, {
		text: (field, text) => (isPaintField(field) ? paintFieldText(text) : text),
		keepsInstances: true,
	});
