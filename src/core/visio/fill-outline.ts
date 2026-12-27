/**
 * The outline that Visio 16 fills for the path of one geometry section (`fill-gaps-native.md`). A
 * MoveTo in the middle lifts the pen for the line only: the fill goes straight on to it, so that two
 * opposite sides fill the whole box between them. An ellipse is closed and stays by itself.
 */
export function visioFillOutline(path: string): string {
	if (!path.includes('M', 1)) return path;
	return path.replace(/(?!^)(Z\s*)?M/g, (move, closed?: string) => (closed ? move : 'L'));
}
