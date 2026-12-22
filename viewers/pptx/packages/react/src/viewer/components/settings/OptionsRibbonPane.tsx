import type {
	PptxUiRibbonCustomizer,
	RibbonLayout,
	RibbonLayoutChangeEvent,
	ToolbarActionId,
	ViewerOptions,
} from 'ooxml-ui/pptx';
import { buildRibbonCustomizerState, SHORTCUT_REFERENCE_ITEMS } from 'ooxml-ui/pptx';
import React, { useEffect, useLayoutEffect, useRef } from 'react';

import { useTranslation } from '../../i18n/use-translation';
import { cn } from '../../utils';

export interface OptionsRibbonPaneProps {
	options: ViewerOptions;
	/** The host's hidden actions: Customize Ribbon leaves the tabs among them out. */
	hiddenActions?: readonly ToolbarActionId[] | undefined;
	onRibbonLayoutChange: (layout: RibbonLayout) => void;
}

/**
 * Options > Customize Ribbon: the shared customizer for PowerPoint's tabs, plus the
 * keyboard-shortcut reference that PowerPoint keeps behind "Keyboard shortcuts: Customize".
 */
export function OptionsRibbonPane({
	options,
	hiddenActions,
	onRibbonLayoutChange,
}: OptionsRibbonPaneProps): React.ReactElement {
	const { t } = useTranslation();
	const customizer = useRef<PptxUiRibbonCustomizer>(null);
	useLayoutEffect(() => {
		if (customizer.current) {
			customizer.current.state = buildRibbonCustomizerState(
				options.ribbon,
				(key) => t(key),
				hiddenActions,
			);
		}
	}, [options.ribbon, hiddenActions, t]);
	useEffect(() => {
		const element = customizer.current;
		const change = (event: Event) =>
			onRibbonLayoutChange((event as RibbonLayoutChangeEvent).detail.layout);
		element?.addEventListener('office-ribbon-layout', change);
		return () => element?.removeEventListener('office-ribbon-layout', change);
	}, [onRibbonLayoutChange]);

	return (
		<div className='space-y-5'>
			<section>
				<h3 className='mb-1 border-b border-border/60 pb-1 text-xs font-semibold uppercase tracking-wide text-muted-foreground'>
					{t('pptx.options.ribbon.tabsTitle')}
				</h3>
				<pptx-ui-ribbon-customizer ref={customizer} />
			</section>

			<section>
				<h3 className='mb-1 border-b border-border/60 pb-1 text-xs font-semibold uppercase tracking-wide text-muted-foreground'>
					{t('pptx.settings.keyboardShortcuts')}
				</h3>
				<div className='space-y-0.5'>
					{SHORTCUT_REFERENCE_ITEMS.map((shortcut, i) => (
						<div
							key={shortcut.actionKey}
							className={cn(
								'flex items-center justify-between gap-3 rounded px-3 py-2',
								i % 2 === 0 ? 'bg-muted/60' : '',
							)}
						>
							<span className='text-xs text-foreground'>{t(shortcut.actionKey)}</span>
							<span className='whitespace-nowrap font-mono text-[11px] text-muted-foreground'>
								{shortcut.shortcut}
							</span>
						</div>
					))}
				</div>
			</section>
		</div>
	);
}
