import { withMixedHomeState } from 'ooxml-ui/pptx';
import type { HomeMixedInput, RibbonHomeViewState } from 'ooxml-ui/pptx';
import { useI18n } from 'vue-i18n';

import { useRibbonGalleryHost } from './useRibbonGalleryHost';

type Controls = RibbonHomeViewState['controls'];

/** {@link withMixedHomeState} for the elements selected now; call the result in a computed. */
export function useMixedHome(
	own: () => Pick<HomeMixedInput, 'table' | 'themeFonts'> = () => ({}),
): (controls: Controls) => Controls {
	const { t } = useI18n();
	const { selection } = useRibbonGalleryHost();
	return (controls) =>
		withMixedHomeState(controls, {
			...own(),
			selection: selection?.value ?? [],
			label: t('pptx.formatPane.mixed'),
		});
}
