import { isControlMixed, mixedControlAttributes } from 'ooxml-ui/pptx';
import type { MixedControl, MixedControlAttributes } from 'ooxml-ui/pptx';
import { inject } from 'vue';
import { useI18n } from 'vue-i18n';

import { FormatSelectionKey } from './format-selection-context';

export interface MixedControls {
	/** Whether the elements the Format pane formats disagree on what `control` shows. */
	is: (control: MixedControl) => boolean;
	/** The attributes that show it on a control; the value of a number box is then `''`. */
	look: (
		control: MixedControl,
		kind?: Parameters<typeof mixedControlAttributes>[1],
	) => MixedControlAttributes;
}

/** The mixed state of the controls a Format pane section draws itself. */
export function useMixedControls(): MixedControls {
	const { t } = useI18n();
	const selection = inject(FormatSelectionKey, () => []);
	const is = (control: MixedControl): boolean => isControlMixed(selection(), control);
	return {
		is,
		look: (control, kind = 'color') =>
			mixedControlAttributes(is(control), kind, t('pptx.formatPane.mixed')),
	};
}
