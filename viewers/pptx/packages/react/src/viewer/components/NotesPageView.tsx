import type { NotesPageChangeEvent, NotesPageSelectEvent, NotesPageViewState } from 'ooxml-ui/pptx';
/**
 * View > Notes Page: a thin adapter around the shared `pptx-ui-notes-page`, which owns the page,
 * its pictures and the notes editor.
 */
import type { TextSegment } from 'pptx-viewer-core';
import React, { useContext, useRef } from 'react';

import { useIsomorphicLayoutEffect } from '../hooks/useIsomorphicLayoutEffect';
import { useTranslation } from '../i18n/use-translation';
import { LinkedContentContext } from './linked-content-context';

export interface NotesPageViewProps {
	state: Omit<NotesPageViewState, 'translate' | 'linkedContent'>;
	onUpdateNotes: (notes: string, segments: TextSegment[], slideIndex: number) => void;
	onSelectSlide: (index: number) => void;
	onClose: () => void;
}

export function NotesPageView(props: NotesPageViewProps): React.ReactElement {
	const { t } = useTranslation();
	const linkedContent = useContext(LinkedContentContext);
	const ref = useRef<HTMLElementTagNameMap['pptx-ui-notes-page']>(null);
	const latest = useRef(props);
	useIsomorphicLayoutEffect(() => {
		latest.current = props;
		if (ref.current) {
			ref.current.state = { ...props.state, linkedContent, translate: t };
		}
	});
	useIsomorphicLayoutEffect(() => {
		const host = ref.current;
		if (!host) {
			return;
		}
		const change = (event: Event) => {
			const { notes, segments, slideIndex } = (event as NotesPageChangeEvent).detail;
			latest.current.onUpdateNotes(notes, segments, slideIndex);
		};
		const select = (event: Event) =>
			latest.current.onSelectSlide((event as NotesPageSelectEvent).detail.slideIndex);
		const close = () => latest.current.onClose();
		host.addEventListener('notes-page-change', change);
		host.addEventListener('notes-page-select', select);
		host.addEventListener('notes-page-close', close);
		return () => {
			// The element leaves the document only after this, too late to report the last words.
			host.commitNotes?.();
			host.removeEventListener('notes-page-change', change);
			host.removeEventListener('notes-page-select', select);
			host.removeEventListener('notes-page-close', close);
		};
	}, []);
	return <pptx-ui-notes-page ref={ref} />;
}
