import { number } from './pdf-svg-style';

/** Letters of a text that are written together. */
export interface PlacedLetters {
	text: string;
	/** Where they start; without an `x`, where the letters before them end. */
	x?: number;
	y: number;
	/** Where each letter starts, from the first; letters without one follow each other. */
	places?: number[];
}

const numbers = (element: Element, name: string): number[] =>
	(element.getAttribute(name) ?? '')
		.split(/[\s,]+/u)
		.filter(Boolean)
		.map((value) => number(value));

/**
 * The letters of `element` when its `x` or `y` is a list, which places each of them, one entry for
 * each UTF-16 code unit. Letters on one line stay together when `joins` allows it, so a word stays
 * one. `start` is for a list that is missing. `undefined` for a text with one place.
 */
export function placedLetters(
	element: Element,
	joins: (letter: string, next: string) => boolean,
	start: { x: number; y: number } = { x: 0, y: 0 },
): PlacedLetters[] | undefined {
	const xs = numbers(element, 'x');
	const ys = numbers(element, 'y');
	if (xs.length < 2 && ys.length < 2) return undefined;
	const pieces: PlacedLetters[] = [];
	let y = ys[0] ?? start.y;
	let index = 0;
	let before = '';
	for (const letter of element.textContent ?? '') {
		const x = xs[index] ?? (index ? undefined : start.x);
		const moved = index > 0 && ys[index] !== undefined && ys[index] !== y;
		y = ys[index] ?? y;
		const last = pieces.at(-1);
		if (last && !moved && x === undefined && !last.places) last.text += letter;
		else if (last?.places && !moved && x !== undefined && joins(before, letter)) {
			last.text += letter;
			last.places.push(x - last.x!);
		} else pieces.push({ text: letter, y, ...(x !== undefined && { x, places: [0] }) });
		before = letter;
		index += letter.length;
	}
	return pieces;
}
