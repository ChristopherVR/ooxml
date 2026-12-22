/**
 * The layouts Home > Convert to SmartArt offers: the built-in ones this engine draws well with a
 * plain bullet list and with a two-level one. The others are left out rather than drawn wrongly;
 * `text-layout-drawing.test.ts` measures both lists, so a fix to the engine fails it until the
 * layout is taken off this one. They stay in SmartArt Design > Layouts and in opened files.
 *
 * @module utils/smartart-builtin-layouts/text-layout-offer
 */
import { listBuiltinSmartArtLayouts, type BuiltinSmartArtLayoutEntry } from './index';

const NOT_OFFERED: ReadonlySet<string> = new Set([
	'Accent Process',
	'Accented Picture',
	'Alternating Picture Circles',
	'Arrow Ribbon',
	'Ascending Picture Accent Process',
	'Balance',
	'Basic Radial',
	'Captioned Pictures',
	'Chevron List',
	'Circle Accent Timeline',
	'Circle Process',
	'Circle Relationship',
	'Circular Picture Callout',
	'Continuous Arrow Process',
	'Converging Arrows',
	'Converging Radial',
	'Counterbalance Arrows',
	'Cycle Matrix',
	'Descending Block List',
	'Descending Process',
	'Detailed Process',
	'Diverging Arrows',
	'Diverging Radial',
	'Funnel',
	'Gear',
	'Grouped List',
	'Hexagon Radial',
	'Horizontal Action List',
	'Horizontal Labeled Hierarchy',
	'Horizontal Multi-Level Hierarchy',
	'Icon Circle Label List',
	'Increasing Arrows Process',
	'Lined List',
	'Meet The Team',
	'Meet The Team Oval',
	'Name and Title Organization Chart',
	'Nested Target',
	'Numbered Linear Arrow Process',
	'Opposing Arrows',
	'Opposing Ideas',
	'Phased Process',
	'Picture Accent Blocks',
	'Picture Accent List',
	'Picture Frame',
	'Picture Grid',
	'Picture Lineup',
	'Picture Organization Chart',
	'Pie Process',
	'Plus and Minus',
	'Radial Cluster',
	'Radial Cycle',
	'Radial List',
	'Radial Picture List',
	'Radial Venn',
	'Reverse List',
	'Segmented Process',
	'Snapshot Picture List',
	'Spiral Picture',
	'Stacked List',
	'Stacked Venn',
	'Tabbed Arc',
	'Table List',
	'Target List',
	'Theme Picture Alternating Accent',
	'Theme Picture Grid',
	'Titled Matrix',
	'Vertical Action List',
	'Vertical Box List',
	'Vertical Bracket List',
	'Vertical Chevron List',
	'Vertical Circle List',
]);

/** The built-in layouts offered for text, in the catalogue's order. */
export function listTextSmartArtLayouts(): BuiltinSmartArtLayoutEntry[] {
	return listBuiltinSmartArtLayouts().filter(({ title }) => !NOT_OFFERED.has(title.trim()));
}
