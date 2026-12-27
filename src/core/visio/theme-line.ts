import { elements } from '../xml/index';
import type { Cells, Report } from './sheet';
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
	if (
		style &&
		elements(style).some(
			(node) =>
				node.localName === 'effectLst' &&
				elements(node).some(
					(effect) =>
						![
							'blur',
							'fillOverlay',
							'prstShdw',
							'outerShdw',
							'glow',
							'softEdge',
							'reflection',
						].includes(effect.localName),
				),
		)
	)
		report(
			'unsupported-theme-effects',
			'The selected theme effect style contains effects that are not rendered.',
		);
}
