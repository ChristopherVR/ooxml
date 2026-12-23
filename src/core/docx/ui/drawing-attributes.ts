// The attributes of a drawing's node, for the views that draw it: a co-author's editor can write
// anything into them, and the document of the editor keeps what it was sent.
import type { TextBoxContent } from '../inline-model';
import type { ShapeSpec } from '../shape-model';
import { parseJson } from './note-data';
import { DRAWING } from './story-data';

/** The shape that the attribute `shape` holds, without what cannot be drawn. */
export const shapeOf = (json: unknown) => DRAWING.shape(parseJson(json)) as ShapeSpec | undefined;

/** The text box that the attribute `textBoxContent` holds, without what cannot be drawn. */
export const textBoxOf = (json: unknown) =>
	DRAWING.textBoxContent(parseJson(json)) as TextBoxContent | undefined;
