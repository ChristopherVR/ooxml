import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';

import type { ParagraphIndent } from './bullet-list';
import type { RenderParagraph } from './paragraph-types';

/** Current editor payload. Missing segments explicitly denotes plain-text fallback. */
export interface InlineTextEditSnapshot {
	elementId: string;
	text: string;
	textSegments?: TextSegment[];
	/** The element's indents, one for each paragraph of `text`, if it has them. */
	paragraphIndents?: ParagraphIndent[] | undefined;
	/** For a format only: the body style it gives, whose paragraph properties the editor shows. */
	textStyle?: TextStyle | undefined;
	/** For a format only: it draws what the model already holds, under text typed since. */
	isModelFormat?: true;
}

export interface InlineListRun {
	token: string;
	segmentIndex: number;
	text: string;
	style: Readonly<TextStyle>;
	isLineBreak?: true;
}

export interface InlineListParagraph {
	token: string;
	sourceIndex: number;
	runs: readonly InlineListRun[];
	presentation: RenderParagraph;
}

/** Descriptor identity also identifies the private provenance registry. */
export interface InlineListSeed {
	elementId: string;
	paragraphs: readonly InlineListParagraph[];
}

export type InlineListParagraphFormat = Pick<
	TextSegment,
	'bulletInfo' | 'paragraphLevel' | 'paragraphProperties'
>;

export type InlineListReadResult =
	| { kind: 'supported'; snapshot: InlineTextEditSnapshot; paragraphs: RenderParagraph[] }
	| { kind: 'unsupported'; reason: string; text: string };

/** Internal state is not exported from the package barrel. */
export interface InlineListSession {
	element: PptxElement;
	segments: TextSegment[];
	originalSegments: TextSegment[];
	paragraphs: Array<{ segments: TextSegment[]; terminator?: TextSegment }>;
	paragraphNodes: WeakMap<Node, number>;
	/** A block that holds the text of another one, which a deletion joined with it. */
	standIns: WeakMap<Node, Node>;
	runNodes: WeakMap<Node, number>;
	boundParagraphs: Set<number>;
	boundRuns: Set<number>;
	paragraphTokens: Map<string, number>;
	runTokens: Map<string, number>;
	runCss: Map<number, string>;
	runHtml: Map<number, string>;
	runChildren: Map<number, Node[]>;
	formats: Map<string, InlineListParagraphFormat>;
	/** The entry of the element's `paragraphIndents` behind each paragraph token. */
	indents: Map<string, ParagraphIndent | undefined>;
}
