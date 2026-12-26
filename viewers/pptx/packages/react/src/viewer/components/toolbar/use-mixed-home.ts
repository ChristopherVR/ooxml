import { withMixedHomeState } from 'ooxml-ui/pptx';
import type { HomeMixedInput, RibbonHomeViewState } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { useCallback } from 'react';

import { useTranslation } from '../../i18n/use-translation';
import type { TableCellEditorState } from '../../types';
import { useRibbonGalleryCommands } from '../ribbon-gallery-context';
import { selectedTableCells } from './text-section-state';

const NONE: readonly PptxElement[] = [];

/** {@link withMixedHomeState} for the elements selected now: the same function until they change. */
export function useMixedHome(
	/** The primary element, whose selected cells `table` holds. */
	element: PptxElement | null | undefined,
	table: TableCellEditorState | null | undefined,
	themeFonts?: HomeMixedInput['themeFonts'],
): (controls: RibbonHomeViewState['controls']) => RibbonHomeViewState['controls'] {
	const { t } = useTranslation();
	const selection = useRibbonGalleryCommands()?.selection ?? NONE;
	const id = element?.id;
	return useCallback(
		(controls) =>
			withMixedHomeState(controls, {
				selection,
				label: t('pptx.formatPane.mixed'),
				themeFonts,
				table: id === undefined ? undefined : { id, cells: selectedTableCells(table) },
			}),
		[selection, t, themeFonts, id, table],
	);
}
