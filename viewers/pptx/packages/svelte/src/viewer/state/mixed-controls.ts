import { isControlMixed, mixedControlAttributes } from 'ooxml-ui/pptx';
import type { MixedControl, MixedControlAttributes } from 'ooxml-ui/pptx';

import { useTranslator } from '../../i18n/context';
import { getFormatSelection } from './live-paragraphs';

export interface MixedControls {
	/** Whether the elements the Format pane formats disagree on what `control` shows. */
	is: (control: MixedControl) => boolean;
	/** The attributes that show it on a control; the value of a number box is then `''`. */
	look: (
		control: MixedControl,
		kind?: Parameters<typeof mixedControlAttributes>[1],
	) => MixedControlAttributes;
}

/** The mixed state of the controls a Format pane section draws itself. Call at component init. */
export function getMixedControls(): MixedControls {
	const t = useTranslator();
	const selection = getFormatSelection();
	const is = (control: MixedControl): boolean => isControlMixed(selection(), control);
	return {
		is,
		look: (control, kind = 'color') =>
			mixedControlAttributes(is(control), kind, t('pptx.formatPane.mixed')),
	};
}
