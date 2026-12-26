import {
	annotationCapturesPointer,
	annotationOverlayZIndex,
	appendPresentationInkPoint,
	cursorForTool,
	erasePresentationInkAt,
	laserPointerDotStyle,
	presentationInkPath,
} from 'ooxml-ui/pptx';
import type {
	PresentationBlackout,
	PresentationInkPoint,
	PresentationInkStroke,
	PresentationPointerTool,
} from 'ooxml-ui/pptx';

export interface AnnotationOverlayOptions {
	stageWrap: HTMLElement;
	slideIndex: number;
	tool: PresentationPointerTool;
	color: string;
	/**
	 * Current blackout state: decides the overlay's stacking level via the
	 * shared `annotationOverlayZIndex` rule (above the blackout sheet while the
	 * screen is blanked, just above the slide otherwise).
	 */
	blackout: PresentationBlackout;
	strokes: readonly PresentationInkStroke[];
	onChange(strokes: PresentationInkStroke[]): void;
	/** A stroke starts or ends under the pointer. */
	onDrawing?(isDrawing: boolean): void;
	onPointerMove?(point: PresentationInkPoint): void;
}

const PEN_WIDTH = 2.5;
const HIGHLIGHTER_WIDTH = 14;

function eventPoint(svg: SVGSVGElement, event: PointerEvent): PresentationInkPoint {
	const rect = svg.getBoundingClientRect();
	return {
		x: Math.min(1, Math.max(0, (event.clientX - rect.left) / Math.max(rect.width, 1))),
		y: Math.min(1, Math.max(0, (event.clientY - rect.top) / Math.max(rect.height, 1))),
	};
}

function createPath(doc: Document, stroke: PresentationInkStroke): SVGPathElement {
	const path = doc.createElementNS('http://www.w3.org/2000/svg', 'path');
	path.setAttribute('d', presentationInkPath(stroke.points));
	path.setAttribute('fill', 'none');
	path.setAttribute('stroke', stroke.color);
	path.setAttribute('stroke-width', String(stroke.width));
	path.setAttribute('stroke-linecap', 'round');
	path.setAttribute('stroke-linejoin', 'round');
	path.setAttribute('vector-effect', 'non-scaling-stroke');
	path.setAttribute('opacity', stroke.tool === 'highlighter' ? '0.4' : '1');
	return path;
}

/** Mount the presentation ink capture layer. Call again after each stage rebuild. */
export function mountAnnotationOverlay(options: AnnotationOverlayOptions): () => void {
	const { stageWrap, slideIndex, tool } = options;
	stageWrap.querySelector('.pptxv-presentation-annotations')?.remove();
	stageWrap.querySelector('.pptxv-presentation-laser')?.remove();
	const capturing = annotationCapturesPointer(tool);

	const doc = stageWrap.ownerDocument;
	const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
	svg.classList.add('pptxv-presentation-annotations');
	svg.setAttribute('viewBox', '0 0 100 100');
	svg.setAttribute('preserveAspectRatio', 'none');
	svg.setAttribute('aria-label', 'Presentation annotations');
	// E2E contract: the element carrying the shared annotation-overlay z-index.
	svg.setAttribute('data-pptx-annotation-overlay', '');
	Object.assign(svg.style, {
		position: 'absolute',
		inset: '0',
		zIndex: String(annotationOverlayZIndex(options.blackout)),
		width: '100%',
		height: '100%',
		cursor: cursorForTool(tool),
		pointerEvents: capturing ? 'auto' : 'none',
		touchAction: capturing ? 'none' : 'auto',
	});
	let strokes = [...options.strokes];
	let current: PresentationInkStroke | null = null;
	let activePointer: number | null = null;
	// The laser dot is an HTML element beside the SVG, not a circle inside it:
	// the SVG's viewBox is stretched to the slide (`preserveAspectRatio="none"`),
	// so a circle there grew with the slide and turned into an oval (#1137).
	const laser = doc.createElement('div');
	laser.className = 'pptxv-presentation-laser';
	laser.setAttribute('aria-hidden', 'true');
	laser.setAttribute('data-pptx-laser', '');
	const placeLaser = (point: PresentationInkPoint): void => {
		Object.assign(laser.style, laserPointerDotStyle(point), {
			zIndex: svg.style.zIndex,
			display: '',
		});
	};
	laser.style.display = 'none';

	const render = (): void => {
		svg.replaceChildren(
			...strokes
				.filter((stroke) => stroke.slideIndex === slideIndex)
				.map((stroke) => createPath(doc, stroke)),
		);
		if (current) {
			svg.append(createPath(doc, current));
		}
	};
	const publish = (next: PresentationInkStroke[]): void => {
		strokes = next;
		options.onChange(next);
		render();
	};
	const onDown = (event: PointerEvent): void => {
		event.preventDefault();
		event.stopPropagation();
		const point = eventPoint(svg, event);
		activePointer = event.pointerId;
		options.onDrawing?.(true);
		svg.setPointerCapture?.(event.pointerId);
		if (tool === 'eraser') {
			publish(erasePresentationInkAt(strokes, slideIndex, point));
			return;
		}
		if (tool === 'pen' || tool === 'highlighter') {
			current = {
				id: `presentation-ink-${crypto.randomUUID()}`,
				slideIndex,
				tool,
				color: tool === 'highlighter' && options.color === '#ef4444' ? '#fde047' : options.color,
				width: tool === 'highlighter' ? HIGHLIGHTER_WIDTH : PEN_WIDTH,
				points: [point],
			};
			render();
		}
	};
	const onMove = (event: PointerEvent): void => {
		const point = eventPoint(svg, event);
		options.onPointerMove?.(point);
		if (tool === 'laser') {
			placeLaser(point);
			return;
		}
		if (activePointer !== event.pointerId) {
			return;
		}
		if (tool === 'eraser') {
			publish(erasePresentationInkAt(strokes, slideIndex, point));
		} else if (current) {
			current = appendPresentationInkPoint(current, point);
			render();
		}
	};
	const finish = (): void => {
		activePointer = null;
		options.onDrawing?.(false);
		if (current?.points.length && current.points.length > 1) {
			publish([...strokes, current]);
		}
		current = null;
		render();
	};
	const onLeave = (): void => {
		laser.style.display = 'none';
		finish();
	};
	if (capturing) {
		svg.addEventListener('pointerdown', onDown);
		svg.addEventListener('pointermove', onMove);
		svg.addEventListener('pointerup', finish);
		svg.addEventListener('pointercancel', finish);
		svg.addEventListener('pointerleave', onLeave);
	}
	stageWrap.append(svg);
	if (tool === 'laser') {
		stageWrap.append(laser);
	}
	render();
	return () => {
		svg.remove();
		laser.remove();
	};
}
