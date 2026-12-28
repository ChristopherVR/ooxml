<script lang="ts">
	import {
		fontPickerHomeControls,
		fontSizeOf,
		homeSnapshotTranslator,
		resolveDefaultFontFamily,
	} from 'ooxml-ui/pptx';
	import type { RibbonHomeRequestEvent } from 'ooxml-ui/pptx';
	/**
	 * FontPickerGroup: the Home > Font family and size selects as the shared
	 * `pptx-ui-ribbon-home-font-picker` element. The element renders the group
	 * wrapper, caption and both `pptx-ui-select` fields; this adapter supplies
	 * the deck's font lists and the current values and applies picked values
	 * through `EditorState.patchSelectedText`.
	 */
	import { hasTextProperties } from 'pptx-viewer-core';

	import { useTranslator } from '../../../../i18n/context';
	import { setFontFamilyPatch, setFontSizePatch } from '../../../editor';
	import type { EditorState } from '../../../editor/editor-state.svelte';
	import {
		tableTextFormatOf,
		tableTextFormatPatch,
	} from '../../../editor/editor-table-text-format';
	import { liveFont } from '../../../state/live-paragraphs';
	import { mixedHome } from './mixed-home';

	const { editor }: { editor: EditorState } = $props();
	const t = useTranslator();
	const el = $derived(editor.selectedElement);
	// A selected table sets the font of every run of its selected cells.
	const table = $derived(tableTextFormatOf(editor, el));
	const active = $derived(el !== undefined && (hasTextProperties(el) || table !== undefined));
	const themeFonts = $derived({
		heading: editor.theme?.fontScheme?.majorFont?.latin,
		body: editor.theme?.fontScheme?.minorFont?.latin,
	});
	// With nothing overriding it, the box shows the family the deck would render.
	const readFont = liveFont();
	const font = $derived(
		readFont({
			element: el,
			themeFonts,
			cells: el?.type === 'table' ? editor.tableCells.cellsFor(el.id) : undefined,
		}),
	);
	const fontFamily = $derived(
		font.fontFamily ??
			resolveDefaultFontFamily(
				(el as { placeholderType?: string } | undefined)?.placeholderType,
				themeFonts,
			),
	);
	const state = $derived({
		controls: mixedHome(
			fontPickerHomeControls(
				{
					enabled: editor.editable && active,
					fontFamily,
					fontSize: font.fontSize ?? (el ? fontSizeOf(el) : 24),
					themeFonts,
					embeddedFonts: editor.embeddedFontFamilies,
					customFonts: editor.pickerFontFamilies,
				},
				t,
			),
			editor,
			t,
			themeFonts,
		),
		translate: homeSnapshotTranslator(['font-picker'], t),
	});

	function request(event: RibbonHomeRequestEvent): void {
		const { id, value } = event.detail;
		if (!editor.editable || !active) {
			return;
		}
		if (table) {
			const size = Number(value);
			const update =
				id === 'home.font.fontFamily'
					? { fontFamily: String(value) }
					: id === 'home.font.fontSize' && Number.isFinite(size) && size > 0
						? { fontSize: size }
						: undefined;
			if (update) {
				editor.patchSelectedText(
					(current) => tableTextFormatPatch(editor, current, () => update) ?? {},
				);
			}
			return;
		}
		if (id === 'home.font.fontFamily') {
			editor.patchSelectedText((current) => setFontFamilyPatch(current, String(value)));
		} else if (id === 'home.font.fontSize') {
			const next = Number(value);
			if (Number.isFinite(next) && next > 0) {
				editor.patchSelectedText((current) => setFontSizePatch(current, next));
			}
		}
	}
</script>

<pptx-ui-ribbon-home-font-picker {state} onhome-request={request}></pptx-ui-ribbon-home-font-picker>
