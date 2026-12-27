import { elements } from '../xml/index';
import type { Cells, Report } from './sheet';
import { NO_COLORS, perFormat } from './theme-color';
import { themeFormat, type ThemeResources } from './theme-resolve';

/** Report only a selected nonempty effect style when the shape requests themed effects. */
export function reportThemeEffects(cells: Cells, resources: ThemeResources, report: Report): void {
	if (
		!['ShdwPattern', 'ShapeShdwShow', 'ReflectionTrans', 'GlowSize', 'SoftEdgesSize'].some(
			(name) => cells.get(name)?.value === 'Themed',
		)
	)
		return;
	const style = themeFormat(cells, 'Effects', resources);
	if (style && hasOtherEffects(style, NO_COLORS, undefined))
		report(
			'unsupported-theme-effects',
			'The selected theme effect style contains effects that are not rendered.',
		);
}
const READ = ['blur', 'fillOverlay', 'prstShdw', 'outerShdw', 'glow', 'softEdge', 'reflection'];
const hasOtherEffects = perFormat((style) =>
	elements(style).some(
		(node) =>
			node.localName === 'effectLst' &&
			elements(node).some((effect) => !READ.includes(effect.localName)),
	),
);
