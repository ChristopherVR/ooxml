import { isControlMixed, mixedControlAttributes } from 'ooxml-ui/pptx';
import type { MixedControl, MixedControlAttributes } from 'ooxml-ui/pptx';
import { useContext } from 'react';

import { useTranslation } from '../../i18n/use-translation';
import { FormatSelectionContext } from './format-selection-context';

export interface MixedControls {
	/** Whether the elements the Format pane formats disagree on what `control` shows. */
	is: (control: MixedControl | undefined) => boolean;
	/** The attributes that show it on a control; the value of a number box is then `''`. */
	look: (
		control: MixedControl | undefined,
		kind?: Parameters<typeof mixedControlAttributes>[1],
	) => MixedControlAttributes;
}

/** The mixed state of the controls a Format pane section draws itself. */
export function useMixedControls(): MixedControls {
	const { t } = useTranslation();
	const selection = useContext(FormatSelectionContext);
	const is = (control: MixedControl | undefined): boolean =>
		control !== undefined && isControlMixed(selection, control);
	return {
		is,
		look: (control, kind = 'color') =>
			mixedControlAttributes(is(control), kind, t('pptx.formatPane.mixed')),
	};
}
