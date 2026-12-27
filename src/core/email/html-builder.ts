// Gathers the blocks of one container of a mail body: inline content into paragraphs (white
// space collapsed as a browser does), list markers and headings, and floated boxes placed before
// the paragraph they float beside.

import type { TextState } from './computed-style';
import type { EmailBlock, EmailInline, EmailParagraph, EmailTextStyle } from './html-blocks';
import { runStyle, type FlowContext } from './html-flow-style';

import { needsBidi, withoutBidiControls } from '../text/bidi-scan';

const round = (value: number) => Math.round(value * 100) / 100;

/** Builds the blocks of one container: inline content gathers into paragraphs. */
export class Builder {
	readonly blocks: EmailBlock[] = [];
	current: EmailParagraph | undefined;
	/** The style of a collapsed space waiting for the next text, which it then precedes. */
	space: EmailTextStyle | undefined;
	readonly lists: { ordered: boolean; next: number }[] = [];
	marker: string | undefined;
	heading: number | undefined;
	/** A `clear` waiting for the next block, which then starts below any float. */
	clear = false;
	constructor(readonly context: FlowContext) {}

	paragraph(text: TextState): EmailParagraph {
		if (this.current) return this.current;
		const paragraph: EmailParagraph = { kind: 'paragraph', inlines: [], indent: this.lists.length };
		if (this.marker) paragraph.marker = this.marker;
		this.marker = undefined;
		if (this.heading) paragraph.heading = this.heading;
		if (text.pre) paragraph.preformatted = true;
		if (text.align) paragraph.align = text.align;
		if (text.direction) paragraph.direction = text.direction;
		if (text.size !== this.context.base) paragraph.size = round(text.size);
		this.cleared(paragraph);
		return (this.current = paragraph);
	}
	flush(): void {
		const current = this.current;
		if (!current) return;
		const last = current.inlines.at(-1);
		if (last?.kind === 'text') last.text = last.text.replace(/(?<![ \t\n])[ \t\n]+$/, '');
		const visible = current.inlines.some(
			(inline) =>
				inline.kind !== 'text' || withoutBidiControls(inline.text).replace(/[ \t\n]+/g, '') !== '',
		);
		// Text that can only run left to right needs no record of where it starts.
		const rightToLeft =
			current.direction === 'rtl' ||
			current.inlines.some((inline) => inline.kind === 'text' && needsBidi(inline.text));
		if (!rightToLeft) {
			if (current.align === 'left') delete current.align;
			else if (current.align === 'end') current.align = 'right';
		}
		if (visible || current.marker) this.blocks.push(current);
		this.current = undefined;
		this.space = undefined;
	}
	push(block: EmailBlock): void {
		this.flush();
		this.cleared(block);
		this.blocks.push(block);
	}
	/** A floated block goes before the open paragraph, which then flows beside it. */
	float(block: EmailBlock): void {
		this.cleared(block);
		this.blocks.push(block);
	}
	cleared(block: EmailBlock): void {
		if (!this.clear) return;
		block.clear = true;
		this.clear = false;
	}
	inline(inline: EmailInline, text: TextState): void {
		this.paragraph(text).inlines.push(inline);
		this.space = undefined;
	}
	text(raw: string, text: TextState): void {
		if (text.size < 0.5) return;
		const value =
			text.transform === 'uppercase'
				? raw.toUpperCase()
				: text.transform === 'lowercase'
					? raw.toLowerCase()
					: raw;
		const style = runStyle(text, this.context.base);
		if (text.pre) {
			value.split(/\r\n|\r|\n/).forEach((line, index) => {
				if (index) this.paragraph(text).inlines.push({ kind: 'break' });
				if (line) this.paragraph(text).inlines.push({ kind: 'text', text: line, ...style });
			});
			return;
		}
		const collapsed = value.replace(/[ \t\r\n\f]+/g, ' ');
		if (collapsed === ' ') {
			if (this.current) this.space = style;
			return;
		}
		let out = collapsed;
		const previous = this.current?.inlines.at(-1);
		if (!previous || previous.kind === 'break') out = out.replace(/^ /, '');
		else if (!out.startsWith(' ')) this.emitSpace();
		this.space = undefined;
		if (out.endsWith(' ')) {
			out = out.slice(0, -1);
			if (this.current || out) this.space = style;
		}
		if (out) this.paragraph(text).inlines.push({ kind: 'text', text: out, ...style });
	}
	/** A character that steers the text's direction, after any waiting space. */
	control(character: string, text: TextState): void {
		this.emitSpace();
		this.paragraph(text).inlines.push({ kind: 'text', text: character });
	}
	/**
	 * Write a waiting space in the style of the text it came from, so a link's underline or a
	 * button's background does not start with the space before it.
	 */
	emitSpace(): void {
		const space = this.space;
		this.space = undefined;
		const previous = this.current?.inlines.at(-1);
		if (!space || !previous || previous.kind === 'break') return;
		this.current!.inlines.push({ kind: 'text', text: ' ', ...space });
	}
}
