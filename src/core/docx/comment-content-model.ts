// What a comment shows besides its text: pictures and tables, read for display only.
import type { CommentDisplayRun } from './model';

/** The most SVG text of one object in a comment, in characters. */
export const MAX_COMMENT_SVG = 1024 * 1024;

/** A picture or another object in a comment. */
export interface CommentPicture {
	/** The picture part, when the object has one this reader shows. */
	partName?: string;
	contentType?: string;
	/** A chart, SmartArt or shape drawn as SVG text, for an image element: never for the page itself. */
	svg?: string;
	widthPx: number;
	heightPx: number;
	altText?: string;
}

export type CommentItem = CommentDisplayRun | { picture: CommentPicture };

export type CommentBlock =
	| { kind: 'paragraph'; items: CommentItem[] }
	| { kind: 'table'; rows: CommentBlock[][][] };
