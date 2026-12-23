const FIRST_NUMBER = /-?(?:\d[\d,]*(?:\.\d*)?|\.\d+)/u;

/** The first number in `text`, as a formula reads a bookmark's text (`Total 5300 here` is 5300). */
export function firstNumber(text: string): number | undefined {
	const match = FIRST_NUMBER.exec(text);
	return match ? Number(match[0].replace(/,/g, '')) : undefined;
}
