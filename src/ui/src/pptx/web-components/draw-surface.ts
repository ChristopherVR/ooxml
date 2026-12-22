import type { InkCoordinate, SlideInkStroke } from 'ooxml-core/pptx/editor/ink';

const SVG_NS = 'http://www.w3.org/2000/svg';

/**
 * The slide's own size, in which ink points and the ruler are kept. A stage is laid out at that
 * size and zoomed with a transform, unless it says so: Vue lays its stage out already zoomed.
 */
export function stageSlideSize(stage: HTMLElement): { width: number; height: number } {
	const { pptxSlideWidth, pptxSlideHeight } = stage.dataset;
	return {
		width: Number(pptxSlideWidth) || stage.offsetWidth,
		height: Number(pptxSlideHeight) || stage.offsetHeight,
	};
}

export function drawOverlay(stage: HTMLElement): SVGSVGElement {
	const { width, height } = stageSlideSize(stage);
	const svg = stage.ownerDocument.createElementNS(SVG_NS, 'svg');
	svg.setAttribute('aria-hidden', 'true');
	svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
	Object.assign(svg.style, {
		position: 'absolute',
		inset: '0',
		width: '100%',
		height: '100%',
		pointerEvents: 'none',
		overflow: 'hidden',
		zIndex: '20',
	});
	stage.append(svg);
	return svg;
}

export function inkOverlayPath(
	svg: SVGSVGElement,
	points: readonly InkCoordinate[],
): SVGPathElement {
	const path = svg.ownerDocument.createElementNS(SVG_NS, 'path');
	setInkOverlayPoints(path, points);
	path.setAttribute('fill', 'none');
	path.setAttribute('stroke-linejoin', 'round');
	path.setAttribute('stroke-linecap', 'round');
	svg.append(path);
	return path;
}

export function setInkOverlayPoints(path: SVGPathElement, points: readonly InkCoordinate[]): void {
	path.setAttribute(
		'd',
		points.map(({ x, y }, index) => `${index ? 'L' : 'M'}${x} ${y}`).join(' '),
	);
}

export function paintLassoSelection(svg: SVGSVGElement, selected: readonly SlideInkStroke[]): void {
	svg.replaceChildren();
	for (const stroke of selected) {
		const path = inkOverlayPath(svg, stroke.points);
		path.setAttribute('stroke', 'var(--office-color-focus-ring, #0078d4)');
		path.setAttribute('stroke-width', String(Math.min(64, stroke.style.width + 5)));
		path.setAttribute('stroke-opacity', '0.55');
	}
}

export function createLassoGesturePath(
	svg: SVGSVGElement,
	points: readonly InkCoordinate[],
): SVGPathElement {
	const path = inkOverlayPath(svg, points);
	path.setAttribute('stroke', 'var(--office-color-focus-ring, #0078d4)');
	path.setAttribute('stroke-width', '2');
	path.setAttribute('stroke-dasharray', '5 4');
	return path;
}

/** Read layout once at pointerdown for the lifetime of a gesture. */
export function captureStagePoint(stage: HTMLElement) {
	const rect = stage.getBoundingClientRect();
	const { width, height } = stageSlideSize(stage);
	const scaleX = width / rect.width;
	const scaleY = height / rect.height;
	return (event: PointerEvent): InkCoordinate => ({
		x: (event.clientX - rect.left) * scaleX,
		y: (event.clientY - rect.top) * scaleY,
	});
}
