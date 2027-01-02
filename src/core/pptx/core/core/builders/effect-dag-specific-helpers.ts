import { CODEC_COLOR_CHOICE_ORDER } from '../../color/color-transforms';
import type { ShapeStyle, XmlObject } from '../../types';

/** Without the table-style alias, which is not a colour of a duotone. */
const COLOR_ELEMENTS = new Set(
	CODEC_COLOR_CHOICE_ORDER.map(([element]) => element).filter((name) => name !== 'a:styleClr'),
);

/**
 * The `a:duotone` colour pair of an effect DAG. The other DAG colour operations are read by the
 * shared interpretation (`drawingml/effect-dag.ts`); a duotone's colours resolve here through the
 * runtime colour codec, against the slide's theme.
 */
export interface DagSpecificContext {
	parseColor: (colorNode: XmlObject | undefined, placeholderColor?: string) => string | undefined;
	ensureArray: (value: unknown) => XmlObject[];
}

export function extractDagDuotone(
	dag: XmlObject,
	style: Partial<ShapeStyle>,
	context: DagSpecificContext,
): void {
	const duotone = dag['a:duotone'] as XmlObject | undefined;
	if (!duotone) {
		return;
	}

	// `parseColor` reads the element that holds a colour, not the colour element itself.
	// In document order, dark first: the object tree keeps the order of differently named elements.
	const colorNodes: XmlObject[] = Object.keys(duotone)
		.filter((element) => COLOR_ELEMENTS.has(element))
		.flatMap((element) =>
			context
				.ensureArray(duotone[element])
				.map((node): XmlObject => ({ [element]: node }) as XmlObject),
		);
	if (colorNodes.length >= 2) {
		style.dagDuotone = {
			color1: context.parseColor(colorNodes[0]) || '#000000',
			color2: context.parseColor(colorNodes[1]) || '#ffffff',
		};
	}
}
