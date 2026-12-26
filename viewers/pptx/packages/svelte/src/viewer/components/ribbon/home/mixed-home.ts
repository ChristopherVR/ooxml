import { withMixedHomeState } from 'ooxml-ui/pptx';
import type { HomeMixedInput, RibbonHomeViewState } from 'ooxml-ui/pptx';

import type { EditorState } from '../../../editor/editor-state.svelte';

/** {@link withMixedHomeState} for the elements selected in `editor`; call it in a `$derived`. */
export function mixedHome(
	controls: RibbonHomeViewState['controls'],
	editor: EditorState,
	t: (key: string) => string,
	themeFonts?: HomeMixedInput['themeFonts'],
): RibbonHomeViewState['controls'] {
	const primary = editor.selectedElement;
	return withMixedHomeState(controls, {
		selection: editor.selectedElements,
		label: t('pptx.formatPane.mixed'),
		themeFonts,
		table:
			primary?.type === 'table'
				? { id: primary.id, cells: editor.tableCells.cellsFor(primary.id) }
				: undefined,
	});
}
