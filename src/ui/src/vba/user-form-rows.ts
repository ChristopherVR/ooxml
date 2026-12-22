/** Whether every row of `from` still has its place in `list`: rows were at most added at the end. */
export const keepsRows = (list: readonly string[] | undefined, from: readonly string[]): boolean =>
	list === from ||
	(!!list && list.length >= from.length && from.every((text, row) => text === list[row]));
