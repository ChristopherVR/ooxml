import { createViewerCommentRead } from 'ooxml-ui/pptx';
import type { CommentReadController, ResolvedCustomization, ViewerOptions } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { useEffect, useRef, useState } from 'react';

import { useTranslation } from '../i18n/use-translation';
import type { ViewerMode } from '../types';

export interface UseCommentReadStateInput {
	state: {
		slides: PptxSlide[];
		activeSlideIndex: number;
		mode: ViewerMode;
		showSlideSorter: boolean;
		showReadingView: boolean;
		containerRef: { readonly current: HTMLElement | null };
	};
	/** The name the host or the user chose, never the fallback author. */
	author: string | undefined;
	customization: ResolvedCustomization;
	options: ViewerOptions;
}

/**
 * Which comments the user has not read: the shared `createViewerCommentRead`, for
 * `CommentReadContext`. It is told after every render and does nothing when nothing changed.
 */
export function useCommentReadState(input: UseCommentReadStateInput): CommentReadController {
	const { t } = useTranslation();
	const latest = useRef({ ...input, t });
	latest.current = { ...input, t };
	const [controller] = useState(() =>
		createViewerCommentRead({
			slides: () => latest.current.state.slides,
			currentSlide: () => latest.current.state.activeSlideIndex,
			viewing: () => {
				const { mode, showSlideSorter, showReadingView } = latest.current.state;
				return (mode === 'edit' || mode === 'preview') && !showSlideSorter && !showReadingView;
			},
			author: () => latest.current.author,
			customization: () => latest.current.customization,
			options: () => latest.current.options,
			root: () => latest.current.state.containerRef.current,
			translate: (key, params) => latest.current.t(key, params ?? {}),
		}),
	);
	useEffect(() => controller.sync());
	useEffect(() => controller.dispose, [controller]);
	return controller;
}
