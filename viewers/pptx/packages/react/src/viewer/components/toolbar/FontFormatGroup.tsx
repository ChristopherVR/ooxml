import {
	describeFontSizeStep,
	fontHomeControls,
	homeToggleValue,
	textFontSizePtToPx,
} from 'ooxml-ui/pptx';
import type { RibbonHomeIntent } from 'ooxml-ui/pptx';
import type { PptxElement, PptxThemeColorRef, TextStyle } from 'pptx-viewer-core';
import React, { useCallback, useMemo } from 'react';

import type { TableCellEditorState } from '../../types';
import type { ChangeCaseMode } from '../../utils/text-case-transform';
import { useRecentColors } from '../inspector/RecentColorsContext';
import { useThemeColorMap } from '../inspector/ThemeColorMapContext';
import { isTextDecorationFlag, textSectionFlags } from './text-section-state';
import { useMixedHome } from './use-mixed-home';
import { WebHomeControls } from './WebHomeControls';

export interface FontFormatGroupProps {
	canMut: boolean;
	canFormat: boolean;
	isTextEl: boolean;
	selectedElement: PptxElement | null;
	tableEditorState?: TableCellEditorState | null;
	effectiveTs?: Partial<TextStyle>;
	isTable: boolean;
	currentColor: string;
	currentColorRef?: PptxThemeColorRef;
	currentHighlight: string;
	onUpdateTextStyle: (updates: Partial<TextStyle>) => void;
	/** Rewrite the selected text's characters (Aa "Change Case"). */
	onTransformTextCase: (mode: ChangeCaseMode) => void;
}

const TEXT_SHADOW_ON = {
	textShadowColor: '#000000',
	textShadowBlur: 2,
	textShadowOffsetX: 1,
	textShadowOffsetY: 1,
	textShadowOpacity: 0.5,
};
const TEXT_SHADOW_OFF = {
	textShadowColor: undefined,
	textShadowBlur: undefined,
	textShadowOffsetX: undefined,
	textShadowOffsetY: undefined,
};

/**
 * Home > Font: the character toggles, Text Shadow, font-size steps, Clear
 * Formatting, Character Spacing, Change Case and the colour pickers as the
 * shared strip. The edits themselves, including the run-level tri-state read
 * at click time, stay with this binding.
 */
export function FontFormatGroup(p: FontFormatGroupProps): React.ReactElement {
	const { canMut, canFormat, isTextEl, selectedElement, tableEditorState, effectiveTs } = p;
	const { onUpdateTextStyle, onTransformTextCase, currentColor, currentHighlight } = p;
	const themeColors = useThemeColorMap();
	const { recentColors, pushColor } = useRecentColors();
	// Pressed state over the whole element; the DOM selection is only read at
	// click time, since the ribbon does not re-render as the caret moves.
	const flags = textSectionFlags(selectedElement, tableEditorState, false);
	const shadow = Boolean(effectiveTs?.textShadowColor);
	const showMixed = useMixedHome(selectedElement, tableEditorState);
	const controls = useMemo(
		() =>
			showMixed(
				fontHomeControls({
					enabled: canMut && canFormat,
					bold: flags.bold === 'on',
					italic: flags.italic === 'on',
					underline: flags.underline === 'on',
					strikethrough: flags.strikethrough === 'on',
					shadow,
					characterSpacing: effectiveTs?.characterSpacing,
					fontColor: {
						value: currentColor,
						ref: p.currentColorRef,
						themeColors,
						recent: recentColors,
					},
					highlight: { value: currentHighlight, recent: recentColors },
				}),
			),
		[
			showMixed,
			canMut,
			canFormat,
			flags.bold,
			flags.italic,
			flags.underline,
			flags.strikethrough,
			shadow,
			effectiveTs?.characterSpacing,
			currentColor,
			p.currentColorRef,
			currentHighlight,
			themeColors,
			recentColors,
		],
	);
	const request = useCallback(
		(id: string, _part?: string, intent?: RibbonHomeIntent) => {
			if (!canFormat || !selectedElement) {
				return;
			}
			const value = intent?.value;
			switch (id) {
				case 'home.font.characterSpacing':
					onUpdateTextStyle({ characterSpacing: Number(value) });
					return;
				case 'home.font.changeCase':
					onTransformTextCase(value as ChangeCaseMode);
					return;
				case 'home.font.fontColor':
					onUpdateTextStyle({ color: String(value), colorRef: intent?.ref });
					pushColor(String(value));
					return;
				case 'home.font.highlightColor':
					onUpdateTextStyle({ highlightColor: String(value) });
					pushColor(String(value));
					return;
			}
			const flag = id.replace('home.font.', '');
			if (isTextDecorationFlag(flag)) {
				// Decide from the runs the user selected (shared tri-state), not from
				// the body style: `!ts?.bold` could never un-bold a run-level bold word.
				const current = textSectionFlags(selectedElement, tableEditorState, true);
				onUpdateTextStyle({ [flag]: homeToggleValue(intent, current[flag] === 'on') });
				return;
			}
			const textual = isTextEl;
			const current = effectiveTs?.fontSize ?? (textual ? textFontSizePtToPx(18) : 18);
			const delta = textual ? textFontSizePtToPx(2) : 2;
			switch (id) {
				case 'home.font.shadow':
					onUpdateTextStyle(homeToggleValue(intent, shadow) ? TEXT_SHADOW_ON : TEXT_SHADOW_OFF);
					break;
				case 'home.font.increaseFontSize':
					onUpdateTextStyle(describeFontSizeStep({ fontSize: current + delta }, (pt) => pt + 2));
					break;
				case 'home.font.decreaseFontSize':
					onUpdateTextStyle(
						describeFontSizeStep(
							{ fontSize: Math.max(textual ? textFontSizePtToPx(1) : 1, current - delta) },
							(pt) => pt - 2,
						),
					);
					break;
				case 'home.font.clearFormatting':
					onUpdateTextStyle({
						bold: false,
						italic: false,
						underline: false,
						strikethrough: false,
						highlightColor: undefined,
					});
			}
		},
		[
			canFormat,
			selectedElement,
			tableEditorState,
			isTextEl,
			effectiveTs,
			shadow,
			onUpdateTextStyle,
			onTransformTextCase,
			pushColor,
		],
	);
	return <WebHomeControls family='font' controls={controls} onRequest={request} />;
}
