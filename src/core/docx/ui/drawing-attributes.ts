// The attributes of a drawing's node, for the views that draw it and the commands that change it: a
// co-author's editor can write anything into them, and the document of the editor keeps what it was
// sent.
import type { InlineImage } from '../inline-model';
import { parseJson } from './parse-json';
import type { DrawingField } from './shape-data';
import { DRAWING } from './story-data';

/** What the attribute `name` of a drawing's node holds, without what cannot be drawn. */
export const drawingField = <Name extends DrawingField>(
	attrs: Readonly<Record<string, unknown>>,
	name: Name,
) => DRAWING[name](parseJson(attrs[name])) as InlineImage[Name];

/** The shape that the attribute `shape` holds, without what cannot be drawn. */
export const shapeOf = (shape: unknown) => drawingField({ shape }, 'shape');

/** The text box that the attribute `textBoxContent` holds, without what cannot be drawn. */
export const textBoxOf = (textBoxContent: unknown) =>
	drawingField({ textBoxContent }, 'textBoxContent');
