import type { FontCatalogInput, RibbonHomeIntent } from 'ooxml-ui/pptx';
import { fontPickerHomeControls } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import React, { useCallback, useMemo } from 'react';

import { useTranslation } from '../../i18n/use-translation';
import type { TableCellEditorState } from '../../types';
import { useMixedHome } from './use-mixed-home';
import { WebHomeControls } from './WebHomeControls';

interface Props extends FontCatalogInput {
	enabled: boolean;
	/** The primary element of the selection and, for a table, its cell cursor. */
	element?: PptxElement | null;
	tableEditorState?: TableCellEditorState | null;
	fontFamily: string;
	fontSize: string;
	onFamily: (family: string) => void;
	onSize: (size: number) => void;
}

/** Home > Font family and size: the shared `pptx-ui-ribbon-home-font-picker` field pair. */
export function FontPickerGroup(p: Props): React.ReactElement {
	const { t } = useTranslation();
	const { enabled, fontFamily, fontSize, themeFonts, embeddedFonts, customFonts } = p;
	const { onFamily, onSize } = p;
	const showMixed = useMixedHome(p.element, p.tableEditorState, themeFonts);
	const controls = useMemo(
		() =>
			showMixed(
				fontPickerHomeControls(
					{ enabled, fontFamily, fontSize, themeFonts, embeddedFonts, customFonts },
					t,
				),
			),
		[showMixed, enabled, fontFamily, fontSize, themeFonts, embeddedFonts, customFonts, t],
	);
	const request = useCallback(
		(id: string, _part?: string, intent?: RibbonHomeIntent) => {
			if (id === 'home.font.fontFamily') {
				onFamily(String(intent?.value));
			} else {
				onSize(Number(intent?.value));
			}
		},
		[onFamily, onSize],
	);
	return <WebHomeControls family='font-picker' controls={controls} onRequest={request} />;
}
