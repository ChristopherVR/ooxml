import type {
	PptxUiPresenterConsoleElement,
	PresentationSnapshot,
	PresenterConsoleIntent,
} from 'ooxml-ui/pptx';
import { mobilePresenterInkRequest, mobilePresenterInkViewState } from 'ooxml-ui/pptx';
import type { CSSProperties, ReactElement } from 'react';

import { useWebControl } from '../hooks/useWebControl';
import { useTranslation } from '../i18n/use-translation';

export interface MobilePresenterInkToolsProps {
	snapshot: PresentationSnapshot;
	onUpdateSnapshot: (patch: Partial<PresentationSnapshot>) => void;
	/** The strip's place in the console layout (its grid area in landscape). */
	style?: CSSProperties;
}

/**
 * The phone presenter console's ink tools: the desktop strip's laser, pen,
 * highlighter and eraser (the shared `pptx-ui-presenter-console`, limited by
 * `mobilePresenterInkViewState`), so the tools keep the desktop's ids, icons,
 * names and pressed state. A press arms the tool, or puts the armed one down.
 */
export function MobilePresenterInkTools(p: MobilePresenterInkToolsProps): ReactElement {
	const { t } = useTranslation();
	const ref = useWebControl<PptxUiPresenterConsoleElement>(
		{ ...mobilePresenterInkViewState(p.snapshot), translate: t },
		{
			'presenter-console-request': (event) => {
				const patch = mobilePresenterInkRequest(
					(event.detail as PresenterConsoleIntent).id,
					p.snapshot,
				);
				if (patch) {
					p.onUpdateSnapshot(patch);
				}
			},
		},
	);
	return <pptx-ui-presenter-console ref={ref} style={p.style} />;
}
