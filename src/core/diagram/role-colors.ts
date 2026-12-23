/** A colour definition's style labels, resolved against a document theme. */
import { resolveDrawingColor } from '../drawingml/drawing-color';
import type { DrawingColor } from '../drawingml/types';
import type { DiagramRoleColorList } from './model';
import type { DiagramColorStyleLabel } from './types';

/** Scheme colour names (`accent1`, `lt1`, ...) and their hex colours. */
export type DiagramColorScheme = Readonly<Record<string, string>>;

/** A scheme colour name read from the file is only an own key (not `constructor`). */
export function schemeValue(
	scheme: DiagramColorScheme | undefined,
	name: string,
): string | undefined {
	return scheme && Object.hasOwn(scheme, name) ? scheme[name] : undefined;
}

/** The colour lists of every label by name, for the layout engine; labels without colours stay out. */
export function diagramRoleColors(
	labels: readonly DiagramColorStyleLabel[],
	scheme: DiagramColorScheme | undefined,
): Record<string, DiagramRoleColorList> {
	const theme = { scheme: (name: string) => schemeValue(scheme, name) };
	const hexes = ({ colors }: { colors: readonly DrawingColor[] }): string[] =>
		colors.flatMap((color) => resolveDrawingColor(color, theme)?.hex ?? []);
	// Without a prototype a label named `__proto__` is a label like any other.
	const roles: Record<string, DiagramRoleColorList> = Object.create(null);
	for (const { name, fill, line, textFill } of labels) {
		const words = hexes(textFill);
		const lists = { fill: hexes(fill), line: hexes(line) };
		if (lists.fill.length + lists.line.length + words.length === 0) continue;
		roles[name] = { ...lists, ...(words.length > 0 && { textFill: words }) };
	}
	return roles;
}
