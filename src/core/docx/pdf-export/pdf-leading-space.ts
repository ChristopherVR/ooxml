import type { LayoutLine } from '../layout/index';

/** Word prints a single leading space separately but measures it with the text that follows. */
export function hasSingleLeadingSpace(line: LayoutLine): boolean {
	const [space, word] = line.fragments;
	return (
		!line.rightToLeft &&
		space?.text === ' ' &&
		!space.listTab &&
		!space.object &&
		!space.leader &&
		space.bidiDirection !== 'rtl' &&
		Boolean(word?.text.trim())
	);
}
