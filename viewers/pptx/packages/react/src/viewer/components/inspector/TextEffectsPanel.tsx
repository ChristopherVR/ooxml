import { TEXT_EFFECT_SECTIONS, textStyleTarget } from 'ooxml-ui/pptx';
import type { TextStyle } from 'pptx-viewer-core';
import React from 'react';

import { useTranslation } from '../../i18n/use-translation';
import { InspectorFields } from './InspectorFields';

interface TextEffectsPanelProps {
	ts: TextStyle | undefined;
	onUpdateTextStyle: (updates: Partial<TextStyle>) => void;
}

/** Text shadow, glow and reflection: the shared descriptors, drawn by the generic renderer. */
export function TextEffectsPanel({
	ts,
	onUpdateTextStyle,
}: TextEffectsPanelProps): React.ReactElement {
	const { t } = useTranslation();
	return (
		<div className='mt-2 rounded border border-border bg-card p-2 space-y-2'>
			<div className='text-[11px] uppercase tracking-wide text-muted-foreground'>
				{t('pptx.textEffects.title')}
			</div>
			<div className='grid grid-cols-2 gap-2'>
				<InspectorFields
					sections={TEXT_EFFECT_SECTIONS}
					target={ts}
					read={textStyleTarget}
					onPatch={onUpdateTextStyle}
				/>
			</div>
		</div>
	);
}
