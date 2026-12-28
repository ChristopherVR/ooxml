<script lang="ts">
	/**
	 * View > Notes Page: a thin adapter around the shared `pptx-ui-notes-page`, which owns the
	 * page, its pictures and the notes editor.
	 */
	import type {
		NotesPageChangeEvent,
		NotesPageObjectsEvent,
		NotesPageSelectEvent,
		NotesPageViewState,
	} from 'ooxml-ui/pptx';
	import type { PptxElement, TextSegment } from 'pptx-viewer-core';

	import { useTranslator } from '../../i18n/context';

	const {
		deck,
		onnotes,
		onobjects,
		onselectslide,
		onclose,
	}: {
		deck: Omit<NotesPageViewState, 'translate'>;
		onnotes: (notes: string, segments: TextSegment[], slideIndex: number) => void;
		onobjects: (slideIndex: number, notesShapes: PptxElement[]) => void;
		onselectslide: (index: number) => void;
		onclose: () => void;
	} = $props();
	const t = useTranslator();
	const state = $derived<NotesPageViewState>({ ...deck, translate: t });
</script>

<pptx-ui-notes-page
	{state}
	onnotes-page-change={(event: NotesPageChangeEvent) =>
		onnotes(event.detail.notes, event.detail.segments, event.detail.slideIndex)
	}
	onnotes-page-objects={(event: NotesPageObjectsEvent) =>
		onobjects(event.detail.slideIndex, event.detail.notesShapes)
	}
	onnotes-page-select={(event: NotesPageSelectEvent) => onselectslide(event.detail.slideIndex)}
	onnotes-page-close={onclose}
></pptx-ui-notes-page>
