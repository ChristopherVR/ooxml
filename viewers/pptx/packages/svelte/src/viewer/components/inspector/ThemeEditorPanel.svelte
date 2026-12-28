<script lang="ts">
	import { themeEditorLabels } from 'ooxml-ui/pptx';
	import type { ThemeEditorApplyEvent, ThemeEditorEdit } from 'ooxml-ui/pptx';
	import type { PptxTheme } from 'pptx-viewer-core';

	import { useTranslator } from '../../../i18n/context';

	const {
		theme,
		canEdit,
		onapply,
		onclose,
		inline = false,
	}: {
		theme: PptxTheme | undefined;
		canEdit: boolean;
		onapply: (edit: ThemeEditorEdit) => void;
		onclose?: () => void;
		inline?: boolean;
	} = $props();
	const t = useTranslator();
</script>

<pptx-ui-theme-editor
	{theme}
	labels={themeEditorLabels(t)}
	disabled={!canEdit}
	inline={inline ? '' : undefined}
	ontheme-editor-apply={(event: Event) => onapply((event as ThemeEditorApplyEvent).detail)}
	ontheme-editor-close={onclose}
></pptx-ui-theme-editor>
