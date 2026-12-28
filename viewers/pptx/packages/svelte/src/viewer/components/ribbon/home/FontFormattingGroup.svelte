<script lang="ts">
	import {
		describeFontSizeStep,
		fontHomeControls,
		homeSnapshotTranslator,
		homeToggleValue,
		tableTextShadowUpdate,
		textColorOf,
		transformInlineListCase,
	} from 'ooxml-ui/pptx';
	import type { ChangeCaseMode, RibbonHomeRequestEvent } from 'ooxml-ui/pptx';
	import { hasTextProperties } from 'pptx-viewer-core';

	import { useTranslator } from '../../../../i18n/context';
	import {
		adjustFontSizePatch,
		changeCasePatch,
		clearFormattingPatch,
		hasTextShadow,
		highlightColorOf,
		setCharacterSpacingPatch,
		setHighlightColorPatch,
		setTextColorPatch,
		toggleStrikethroughPatch,
		toggleTextFlagPatch,
		toggleTextShadowPatch,
	} from '../../../editor';
	import type { EditorState } from '../../../editor/editor-state.svelte';
	import {
		tableTextChangeCasePatch,
		tableTextFormatOf,
		tableTextFormatPatch,
	} from '../../../editor/editor-table-text-format';
	import FontPickerGroup from './FontPickerGroup.svelte';
	import { mixedHome } from './mixed-home';

	/**
	 * The whole Home Font strip is the shared `pptx-ui-ribbon-home-font` element:
	 * character toggles, Text Shadow, size steps, Clear Formatting, Character
	 * Spacing, Change Case and the font and highlight colour popovers. Every
	 * edit still goes through `EditorState.patchSelectedText`.
	 */
	const { editor }: { editor: EditorState } = $props();
	const t = useTranslator();

	const element = $derived(editor.selectedElement);
	// A selected table formats every run of its selected cells (PowerPoint).
	const table = $derived(tableTextFormatOf(editor, element));
	const active = $derived(
		editor.editable && element !== undefined && (hasTextProperties(element) || table !== undefined),
	);
	const style = $derived(element && hasTextProperties(element) ? element.textStyle : undefined);
	const state = $derived({
		controls: mixedHome(
			fontHomeControls({
				enabled: active,
				bold: Boolean(table?.bold ?? style?.bold),
				italic: Boolean(table?.italic ?? style?.italic),
				underline: Boolean(table?.underline ?? style?.underline),
				strikethrough: Boolean(table?.strikethrough ?? style?.strikethrough),
				shadow: table ? Boolean(table.textShadowColor) : hasTextShadow(element),
				characterSpacing: table ? table.characterSpacing : style?.characterSpacing,
				fontColor: {
					value: table?.color ?? (element ? textColorOf(element) : '#000000'),
					ref: table ? undefined : style?.colorRef,
					themeColors: editor.themeColorMap,
					recent: editor.mruColors,
				},
				highlight: {
					value: (table?.highlightColor ?? (element ? highlightColorOf(element) : '')) || '#ffff00',
					recent: editor.mruColors,
				},
			}),
			editor,
			t,
		),
		translate: homeSnapshotTranslator(['font'], t),
	});

	/** Table cells take the character formats through the shared range op. */
	function requestTable(
		name: string,
		value: unknown,
		intent: RibbonHomeRequestEvent['detail'],
	): boolean {
		if (!table) {
			return false;
		}
		if (name === 'changeCase') {
			const mode = value as ChangeCaseMode;
			editor.patchSelectedText((current) => tableTextChangeCasePatch(editor, current, mode) ?? {});
			return true;
		}
		const size = (pt: number) => ({ fontSize: Math.min(400, Math.max(1, pt)) });
		const build = (current: NonNullable<typeof table>) => {
			switch (name) {
				case 'bold':
				case 'italic':
				case 'underline':
				case 'strikethrough':
					return { [name]: homeToggleValue(intent, current[name]) };
				case 'shadow':
					return tableTextShadowUpdate(!homeToggleValue(intent, Boolean(current.textShadowColor)));
				case 'clearFormatting':
					return {
						bold: false,
						italic: false,
						underline: false,
						strikethrough: false,
						highlightColor: undefined,
						characterSpacing: 0,
						...tableTextShadowUpdate(true),
					};
				case 'increaseFontSize':
					return describeFontSizeStep(size((current.fontSize ?? 18) + 2), (pt) => pt + 2);
				case 'decreaseFontSize':
					return describeFontSizeStep(size((current.fontSize ?? 18) - 2), (pt) => pt - 2);
				case 'fontColor':
					return { color: String(value) };
				case 'highlightColor':
					return { highlightColor: String(value) };
				case 'characterSpacing':
					return { characterSpacing: Number(value) };
				default:
					return undefined;
			}
		};
		if (build(table) === undefined) {
			return false;
		}
		editor.patchSelectedText(
			(current) => tableTextFormatPatch(editor, current, (now) => build(now) ?? {}) ?? {},
		);
		if (name === 'fontColor' || name === 'highlightColor') {
			editor.recordRecentColor(String(value));
		}
		return true;
	}

	function request(event: RibbonHomeRequestEvent): void {
		const { id, value, ref, mixed } = event.detail;
		if (requestTable(id.replace('home.font.', ''), value, event.detail)) {
			return;
		}
		switch (id.replace('home.font.', '')) {
			case 'bold':
			case 'italic':
			case 'underline': {
				const flag = id.replace('home.font.', '') as 'bold' | 'italic' | 'underline';
				editor.patchSelectedText((current) => toggleTextFlagPatch(current, flag, mixed));
				break;
			}
			case 'strikethrough':
				editor.patchSelectedText((current) => toggleStrikethroughPatch(current, mixed));
				break;
			case 'shadow':
				editor.patchSelectedText((current) => toggleTextShadowPatch(current, mixed));
				break;
			case 'increaseFontSize':
				editor.patchSelectedText((current) => adjustFontSizePatch(current, 2));
				break;
			case 'decreaseFontSize':
				editor.patchSelectedText((current) => adjustFontSizePatch(current, -2));
				break;
			case 'clearFormatting':
				editor.patchSelectedText((current) => clearFormattingPatch(current));
				break;
			case 'characterSpacing':
				editor.patchSelectedText((current) => setCharacterSpacingPatch(current, Number(value)));
				break;
			case 'changeCase': {
				const mode = value as Parameters<typeof changeCasePatch>[1];
				editor.patchSelectedText((current, snapshot) => {
					if (!snapshot) {
						return changeCasePatch(current, mode);
					}
					const { text, textSegments } = transformInlineListCase(snapshot, null, mode);
					return { text, textSegments };
				});
				break;
			}
			case 'fontColor':
				editor.patchSelectedText((current) => setTextColorPatch(current, String(value), ref));
				editor.recordRecentColor(String(value));
				break;
			case 'highlightColor':
				editor.patchSelectedText((current) => setHighlightColorPatch(current, String(value)));
				editor.recordRecentColor(String(value));
		}
	}
</script>

<div data-pptx-chrome="font-controls">
	<FontPickerGroup {editor} />
	<pptx-ui-ribbon-home-font {state} onhome-request={request}></pptx-ui-ribbon-home-font>
</div>
