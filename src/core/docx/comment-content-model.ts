// What a comment shows besides its text: pictures and tables, read for display only.
import type { CommentDisplayRun } from './model';

/** A picture or another object in a comment. */
export interface CommentPicture {
	/** The picture part, when the object has one this reader shows. */
	partName?: string;
	contentType?: string;
	widthPx: number;
	heightPx: number;
	altText?: string;
}

export type CommentItem = CommentDisplayRun | { picture: CommentPicture };

export type CommentBlock =
	| { kind: 'paragraph'; items: CommentItem[] }
	| { kind: 'table'; rows: CommentBlock[][][] };
