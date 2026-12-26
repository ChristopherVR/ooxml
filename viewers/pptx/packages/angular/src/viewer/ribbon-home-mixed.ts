import { inject } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { withMixedHomeState } from 'ooxml-ui/pptx';
import type { HomeMixedInput, RibbonHomeViewState } from 'ooxml-ui/pptx';

import { EditorStateService } from './editor-state.service';
import { ngxTranslate } from './ribbon-home-lang';

type Controls = RibbonHomeViewState['controls'];

/** {@link withMixedHomeState} for the elements selected on `slideIndex`; call it in a view method. */
export function injectMixedHome(
	slideIndex: () => number,
): (controls: Controls, own?: Pick<HomeMixedInput, 'table' | 'themeFonts'>) => Controls {
	const editor = inject(EditorStateService);
	const translate = ngxTranslate(inject(TranslateService, { optional: true }));
	return (controls, own) =>
		withMixedHomeState(controls, {
			...own,
			selection: editor.selectedIds().flatMap((id) => editor.elementById(slideIndex(), id) ?? []),
			label: translate('pptx.formatPane.mixed'),
		});
}
