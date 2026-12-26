import type { PptxSmartArtData, SmartArtLayoutType } from 'pptx-viewer-core';
import { SWITCHABLE_LAYOUT_TYPES } from 'pptx-viewer-core';
import React from 'react';

import { useTranslation } from '../../i18n/use-translation';
import { cn } from '../../utils';
import { useRibbonGalleryCommands } from '../ribbon-gallery-context';
import { THUMB_COMPONENTS } from './smartart-layout-thumbnails';

/* ------------------------------------------------------------------ */
/*  Types                                                             */
/* ------------------------------------------------------------------ */

interface SmartArtLayoutSwitcherProps {
	/** The diagram the layout is for. */
	elementId: string;
	/** Current SmartArt data for the selected element. */
	smartArtData: PptxSmartArtData;
	/** Whether the user can edit (not read-only / template). */
	canEdit: boolean;
}

/* ------------------------------------------------------------------ */
/*  Layout Thumbnail Descriptors                                      */
/* ------------------------------------------------------------------ */

interface LayoutDescriptor {
	type: SmartArtLayoutType;
	i18nKey: string;
}

const LAYOUT_DESCRIPTORS: readonly LayoutDescriptor[] = /* @__PURE__ */ SWITCHABLE_LAYOUT_TYPES.map(
	(type) => ({
		type,
		i18nKey: `pptx.smartart.category.${type}`,
	}),
);

/* ------------------------------------------------------------------ */
/*  Component                                                         */
/* ------------------------------------------------------------------ */

/**
 * SmartArt layout switcher grid.
 *
 * Presents a visual grid of layout thumbnails. Clicking a thumbnail
 * switches the SmartArt to that layout while preserving all node data,
 * connections, and styling: the same switch as the ribbon's Layouts gallery.
 */
export function SmartArtLayoutSwitcher({
	elementId,
	smartArtData,
	canEdit,
}: SmartArtLayoutSwitcherProps): React.ReactElement {
	const { t } = useTranslation();
	const commands = useRibbonGalleryCommands();
	const currentLayout = smartArtData.resolvedLayoutType ?? 'list';

	const handleLayoutSwitch = (newLayout: SmartArtLayoutType): void => {
		// Also for the current layout: it takes back a pick that still waits for its download.
		if (canEdit) {
			commands?.dispatch({ kind: 'smartArtLayout', elementId, layout: newLayout });
		}
	};

	return (
		<div className='space-y-1.5'>
			<span className='text-[11px] text-muted-foreground'>{t('pptx.smartart.switchLayout')}</span>
			<div className='grid grid-cols-3 gap-1.5'>
				{LAYOUT_DESCRIPTORS.map(({ type, i18nKey }) => {
					const isActive = currentLayout === type;
					const ThumbComponent = THUMB_COMPONENTS[type];

					return (
						<button
							key={type}
							type='button'
							data-testid={`smartart-layout-${type}`}
							disabled={!canEdit}
							aria-pressed={isActive}
							className={cn(
								'flex flex-col items-center gap-0.5 rounded border p-1.5 transition-colors',
								'text-[9px] leading-tight',
								isActive
									? 'border-primary bg-primary/15 text-primary'
									: 'border-border text-muted-foreground hover:bg-muted hover:text-foreground',
								!canEdit && 'opacity-50 cursor-not-allowed',
							)}
							onClick={() => handleLayoutSwitch(type)}
							title={t(i18nKey)}
						>
							<div className='w-10 h-7'>{ThumbComponent ? <ThumbComponent /> : null}</div>
							<span className='truncate w-full text-center'>{t(i18nKey)}</span>
						</button>
					);
				})}
			</div>
		</div>
	);
}
