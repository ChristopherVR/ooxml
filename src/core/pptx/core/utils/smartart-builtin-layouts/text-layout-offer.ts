/**
 * The layouts Home > Convert to SmartArt offers: the built-in ones this engine draws well with a
 * plain bullet list and with a two-level one, and that look like PowerPoint's. The others are left out
 * rather than drawn wrongly;
 * `text-layout-drawing.test.ts` measures both lists, so a fix to the engine fails it until the
 * layout is taken off this one. They stay in SmartArt Design > Layouts and in opened files.
 *
 * @module utils/smartart-builtin-layouts/text-layout-offer
 */
import { listBuiltinSmartArtLayouts, type BuiltinSmartArtLayoutEntry } from './index';

/**
 * These pass the measure but do not look like PowerPoint's drawing (compared 2026-12-29): the words
 * are hidden or clipped, or the items wrap into other rows and columns.
 */
export const UNLIKE_POWERPOINT: ReadonlySet<string> = new Set([
	'Circle Process',
	'Descending Process',
	'Diverging Arrows',
	'Meet The Team',
	'Meet The Team Oval',
	'Picture Lineup',
]);

/** These lose, cover, cut off or shrink an item. */
const NOT_DRAWN_WELL: ReadonlySet<string> = new Set([
	'Accented Picture',
	'Alternating Picture Circles',
	'Arrow Ribbon',
	'Balance',
	'Basic Radial',
	'Captioned Pictures',
	'Circle Relationship',
	'Circular Picture Callout',
	'Continuous Arrow Process',
	'Converging Radial',
	'Counterbalance Arrows',
	'Cycle Matrix',
	'Diverging Radial',
	'Gear',
	'Hexagon Radial',
	'Horizontal Labeled Hierarchy',
	'Icon Circle Label List',
	'Increasing Arrows Process',
	'Name and Title Organization Chart',
	'Nested Target',
	'Numbered Linear Arrow Process',
	'Opposing Arrows',
	'Opposing Ideas',
	'Phased Process',
	'Picture Accent Blocks',
	'Picture Frame',
	'Picture Grid',
	'Picture Organization Chart',
	'Plus and Minus',
	'Radial Cluster',
	'Radial Cycle',
	'Radial List',
	'Radial Picture List',
	'Radial Venn',
	'Reverse List',
	'Snapshot Picture List',
	'Spiral Picture',
	'Table List',
	'Theme Picture Alternating Accent',
	'Theme Picture Grid',
	'Titled Matrix',
	'Vertical Box List',
	'Vertical Bracket List',
	'Vertical Chevron List',
	'Vertical Circle List',
]);

/** The built-in layouts offered for text, in the catalogue's order. */
export function listTextSmartArtLayouts(): BuiltinSmartArtLayoutEntry[] {
	return listBuiltinSmartArtLayouts().filter(
		({ title }) => !NOT_DRAWN_WELL.has(title.trim()) && !UNLIKE_POWERPOINT.has(title.trim()),
	);
}
