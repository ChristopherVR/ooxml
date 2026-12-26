import type { ElementBulletKind, RibbonHomeIntent } from 'ooxml-ui/pptx';
import {
	homeGalleryApply,
	homeGalleryControls,
	paragraphHomeAction,
	paragraphHomeControls,
	paragraphHomeFormat,
	steppedParagraphIndent,
	withHomeGalleries,
} from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import React, { useCallback, useMemo } from 'react';

import { useLiveParagraphStyle } from '../../hooks/useLiveParagraphStyle';
import { useTranslation } from '../../i18n/use-translation';
import { useRibbonGalleryCommands } from '../ribbon-gallery-context';
import { groupAttr } from './PowerPointRibbonControls';
import { useMixedHome } from './use-mixed-home';
import { WebHomeControls } from './WebHomeControls';

export interface ParagraphGroupProps {
	canMut: boolean;
	canFormat: boolean;
	bulletKind: ElementBulletKind;
	/** The element whose open editor says which paragraph an indent starts from. */
	selectedElement?: PptxElement | null;
	effectiveTs?: Partial<TextStyle>;
	onToggleBullets: (kind: 'bullet' | 'numbered') => void;
	onUpdateTextStyle: (updates: Partial<TextStyle>) => void;
}

/**
 * Home > Paragraph: the shared strip renders the Bullets / Numbering toggles
 * with their library galleries, the indent and alignment buttons, line spacing,
 * text direction and columns. Each intent runs this binding's undoable edit.
 */
export function ParagraphGroup(p: ParagraphGroupProps): React.ReactElement {
	const { t } = useTranslation();
	const { canMut, canFormat, effectiveTs, selectedElement, onUpdateTextStyle, onToggleBullets } = p;
	const commands = useRibbonGalleryCommands();
	// The paragraphs being edited; a table has none of its own and shows its cells' style.
	const paragraphStyle = useLiveParagraphStyle(selectedElement) ?? effectiveTs;
	const enabled = canMut && canFormat;
	const showMixed = useMixedHome(selectedElement, null);
	const controls = useMemo(
		() =>
			withHomeGalleries(
				showMixed(
					paragraphHomeControls({
						enabled,
						list: p.bulletKind === 'mixed' ? 'none' : p.bulletKind,
						...paragraphHomeFormat(paragraphStyle),
					}),
				),
				homeGalleryControls('paragraph', commands?.context ?? { element: null }, enabled),
				Boolean(commands?.editable) && enabled,
			),
		[showMixed, enabled, p.bulletKind, paragraphStyle, commands?.context, commands?.editable],
	);
	const request = useCallback(
		(id: string, _part?: string, intent?: RibbonHomeIntent) => {
			if (!canFormat) {
				return;
			}
			const value = intent?.value;
			switch (id) {
				case 'home.paragraph.bullets':
				case 'home.paragraph.numbering':
					if (value === undefined) {
						const kind = id === 'home.paragraph.bullets' ? 'bullet' : 'numbered';
						if (intent?.mixed) {
							// Some selected elements have this list already: the others get it too.
							onUpdateTextStyle({ listType: kind });
						} else {
							onToggleBullets(kind);
						}
					} else if (commands?.editable) {
						const result = homeGalleryApply('paragraph', id, String(value), commands.context);
						if (result) {
							commands.dispatch(result);
						}
					}
					return;
				case 'home.paragraph.alignText':
				case 'home.paragraph.convertToSmartArt':
					if (value !== undefined && commands?.editable) {
						const result = homeGalleryApply('paragraph', id, String(value), commands.context);
						if (result) {
							commands.dispatch(result);
						}
					}
					return;
				case 'home.paragraph.lineSpacing':
					onUpdateTextStyle({ lineSpacing: Number(value) });
					return;
				case 'home.paragraph.textDirection':
					onUpdateTextStyle({ textDirection: value as TextStyle['textDirection'] });
					return;
				case 'home.paragraph.columns':
					onUpdateTextStyle({ columnCount: Number(value) });
					return;
			}
			const action = paragraphHomeAction(id);
			if (action?.kind === 'indent') {
				onUpdateTextStyle(steppedParagraphIndent(selectedElement, action.delta, effectiveTs));
			} else if (action) {
				onUpdateTextStyle({ align: action.align });
			}
		},
		[canFormat, effectiveTs, selectedElement, onUpdateTextStyle, onToggleBullets, commands],
	);

	return (
		<div className='flex flex-col items-center gap-0.5' {...groupAttr('home.paragraph')}>
			<div className='flex items-center gap-1' data-pptx-chrome='paragraph-controls'>
				<WebHomeControls family='paragraph' controls={controls} onRequest={request} />
			</div>
			<span data-pptx-chrome='ribbon-group-label'>{t('pptx.ribbon.paragraph')}</span>
		</div>
	);
}
