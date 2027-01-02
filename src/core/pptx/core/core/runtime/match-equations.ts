/** Which equations the placeholders of an edited text stand for, by the text beside them. */

/** How many characters beside an equation tell it from the others. */
const CONTEXT = 24;
/** Placeholders times equations compared; above that they are taken in their order. */
const MAX_COMPARED = 40_000;
/** One pair more counts more than all the text beside the others can. */
const PAIR = 10_000;

/** How many characters `a` and `b` share from where the equation is: their end, or their start. */
function sharedLength(a: string, b: string, side: 'end' | 'start'): number {
	const length = Math.min(a.length, b.length, CONTEXT);
	const at = (text: string, index: number) =>
		side === 'end' ? text[text.length - 1 - index] : text[index];
	let shared = 0;
	while (shared < length && at(a, shared) === at(b, shared)) shared += 1;
	return shared;
}

/**
 * For each placeholder, the index of its equation, or `undefined` when it is text. `now` and `old`
 * are the texts between the placeholders and between the equations. As many as possible are
 * equations, in their order; the text beside them tells which are, and without a difference the
 * first ones.
 */
export function matchEquations(
	now: readonly string[],
	old: readonly string[],
): (number | undefined)[] {
	const places = now.length - 1;
	const equations = old.length - 1;
	if (places === equations || places * equations > MAX_COMPARED)
		return Array.from({ length: places }, (_, index) => (index < equations ? index : undefined));
	const alike = (place: number, equation: number): number =>
		PAIR +
		sharedLength(now[place]!, old[equation]!, 'end') +
		sharedLength(now[place + 1]!, old[equation + 1]!, 'start');
	/** The best sum from a place and an equation on. */
	const best = Array.from({ length: places + 1 }, () => new Float64Array(equations + 1));
	for (let place = places - 1; place >= 0; place--) {
		for (let equation = equations - 1; equation >= 0; equation--) {
			best[place]![equation] = Math.max(
				best[place + 1]![equation]!,
				best[place]![equation + 1]!,
				alike(place, equation) + best[place + 1]![equation + 1]!,
			);
		}
	}
	const found: (number | undefined)[] = [];
	let equation = 0;
	for (let place = 0; place < places; place++) {
		const sum = best[place]![equation]!;
		while (equation < equations && best[place]![equation + 1] === sum) {
			if (alike(place, equation) + best[place + 1]![equation + 1]! === sum) break;
			equation += 1;
		}
		const isPair =
			equation < equations && alike(place, equation) + best[place + 1]![equation + 1]! === sum;
		found.push(isPair ? equation : undefined);
		if (isPair) equation += 1;
	}
	return found;
}
