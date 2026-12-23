/**
 * `SlideLayer` - a simplified, non-interactive slide render (like
 * `SlideThumbnail`), used by both the single-layer and multi-fragment
 * transition overlays. Split out of `PresentationTransitionOverlay.tsx` so
 * `FragmentedTransitionLayer.tsx` can reuse it without a circular import.
 */
import { cssPaint, cssPictureUrl, visibleTemplateElements } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import React from 'react';

import type { CanvasSize } from '../types';
import { normalizeHexColor } from '../utils';
import type { ElementRenderErrorHandler } from './ElementErrorBoundary';
import { useLinkedContentView } from './linked-content-context';
import { SlideBackgroundImageLayer } from './SlideBackgroundImageLayer';
import { StaticElementRenderer } from './StaticElementRenderer';

export interface SlideLayerProps {
	onElementRenderError?: ElementRenderErrorHandler;
	slide: PptxSlide;
	templateElements: PptxElement[];
	canvasSize: CanvasSize;
}

export function SlideLayer({
	slide: modelSlide,
	templateElements,
	canvasSize,
	onElementRenderError,
}: SlideLayerProps): React.ReactElement {
	const slide = useLinkedContentView(modelSlide);
	const safeWidth = Math.max(canvasSize.width, 1);
	const safeHeight = Math.max(canvasSize.height, 1);
	const picture = cssPictureUrl(slide.backgroundImage);
	const elements = [...visibleTemplateElements(slide, templateElements), ...slide.elements];

	return (
		<div
			className='relative overflow-hidden'
			style={{
				width: safeWidth,
				height: safeHeight,
				backgroundColor: slide.backgroundColor
					? normalizeHexColor(slide.backgroundColor, '#ffffff')
					: '#ffffff',
				backgroundImage: picture ?? cssPaint(slide.backgroundGradient),
				backgroundSize: picture ? 'cover' : undefined,
				backgroundPosition: picture ? 'center' : undefined,
			}}
		>
			<SlideBackgroundImageLayer slide={slide} />
			{elements.map((element, index) => (
				<StaticElementRenderer
					key={element.id}
					element={element}
					activeSlide={slide}
					allSlides={[slide]}
					zIndex={index}
					onElementRenderError={onElementRenderError}
				/>
			))}
		</div>
	);
}
