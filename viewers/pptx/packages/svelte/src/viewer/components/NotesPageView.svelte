<script lang="ts">
	/**
	 * View > Notes Page: a thin adapter around the shared `pptx-ui-notes-page`, which owns the
	 * page, its pictures and the notes editor.
	 */
	import type { NotesPageChangeEvent, NotesPageSelectEvent, NotesPageViewState } from 'ooxml-ui/pptx';
	import type { TextSegment } from 'pptx-viewer-core';

	import { useTranslator } from '../../i18n/context';

	const {
		deck,
		onnotes,
		onselectslide,
		onclose,
	}: {
		deck: Omit<NotesPageViewState, 'translate'>;
		onnotes: (notes: string, segments: TextSegment[], slideIndex: number) => void;
		onselectslide: (index: number) => void;
		onclose: () => void;
	} = $props();
	const t = useTranslator();
	const state = $derived<NotesPageViewState>({ ...deck, translate: t });
</script>

<pptx-ui-notes-page
	{state}
	onnotes-page-change={(event: NotesPageChangeEvent) => onnotes(event.detail.notes, event.detail.segments, event.detail.slideIndex)}
	onnotes-page-select={(event: NotesPageSelectEvent) => onselectslide(event.detail.slideIndex)}
	onnotes-page-close={onclose}
></pptx-ui-notes-page>
