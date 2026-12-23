// The borders of RTF table rows, cells and paragraphs. One word opens a side (`\clbrdrt`,
// `\trbrdrh`, `\brdrb`, `\box`) and the words after it describe the line (`\brdrs`, `\brdrw`,
// `\brdrcf`, `\brsp`).

const STYLES: Readonly<Record<string, string>> = {
	brdrdb: 'double',
	brdrdot: 'dotted',
	brdrnone: 'none',
	brdrnil: 'none',
	brdrtbl: 'none',
};

export class RtfBorder {
	/** Unset while no word gave the side a line, or none. */
	style: string | undefined;
	/** The room between the line and a paragraph's text, in points. */
	space = 0;
	#width = 0.5;
	#color = '#000000';
	/** Take in a control word; false when it does not describe a line. */
	apply(word: string, value: number | undefined, color: string | undefined): boolean {
		if (word === 'brsp') this.space = Math.min(Math.max(value ?? 0, 0), 620) / 20;
		else if (!word.startsWith('brdr')) return false;
		else if (word === 'brdrw') this.#width = Math.min(Math.max(value ?? 0, 0), 255) / 20;
		else if (word === 'brdrcf') this.#color = color ?? '#000000';
		else if (word !== 'brdrsh')
			this.style = STYLES[word] ?? (word.startsWith('brdrdash') ? 'dashed' : 'solid');
		return true;
	}
	/** The CSS value of the side, or `undefined` when it draws nothing. */
	get css(): string | undefined {
		return this.style && this.style !== 'none' && this.#width
			? `${this.#width}pt ${this.style} ${this.#color}`
			: undefined;
	}
}

/** The sides of a cell or paragraph by the letter RTF gives them, in the order CSS writes them. */
export const RTF_SIDES = { t: 'top', r: 'right', b: 'bottom', l: 'left' } as const;
export type RtfSide = keyof typeof RTF_SIDES;
export const RTF_SIDE_NAMES = Object.entries(RTF_SIDES) as [RtfSide, string][];
