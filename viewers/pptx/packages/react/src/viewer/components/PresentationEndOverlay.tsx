import React from 'react';

import { useTranslation } from '../i18n/use-translation';

/**
 * Black "End of slide show" screen shown after advancing past the last
 * slide when Options > Advanced > "End with black slide" is on. A click
 * (or the next forward advance) exits the presentation.
 *
 * Without `onExit` (an audience display, which cannot leave the show) the
 * screen is inert and its caption, `labelKey`, does not offer to exit (#1138).
 */
export function PresentationEndOverlay({
	onExit,
	labelKey = 'pptx.presentation.endOfSlideShow',
}: {
	onExit?: (() => void) | undefined;
	labelKey?: string;
}): React.ReactElement {
	const { t } = useTranslation();
	return (
		<button
			type='button'
			data-pptx-end-of-show=''
			onClick={onExit}
			disabled={!onExit}
			className='absolute inset-0 z-[90] flex cursor-default items-start bg-black text-left'
		>
			<span className='px-4 py-3 text-[12px] text-white/70'>{t(labelKey)}</span>
		</button>
	);
}
