import {
	defineRuler,
	type OfficeUiRuler,
	type RulerBand,
	type RulerMarkerEventDetail,
} from '../chrome/ruler';
import type { ParagraphFormat } from './paragraph-format';

/** A paragraph tab stop shown on the horizontal ruler, measured from the left margin in CSS px. */
export interface RulerTabStop {
	position: number;
	align: string;
}

/** Everything the ruler draws, in CSS pixels at 100% zoom (96 per inch). */
export interface RulerGeometry {
	pageWidth: number;
	marginLeft: number;
	marginRight: number;
	/** Current paragraph's indents, measured from the margins. */
	indentLeft: number;
	indentRight: number;
	/** Extra first-line offset from the left indent: positive first line, negative hanging. */
	firstLine: number;
	/** Current paragraph's resolved tab stops, measured from the left margin. */
	tabStops?: readonly RulerTabStop[];
	/** Multi-column gutters and table cell boundaries drawn on the horizontal ruler. */
	bands?: readonly RulerBand[];
}

export const PX_PER_INCH = 96;

/** Marker positions from the page's left edge: first-line, left indent, right indent. */
export function markerPositions(geometry: RulerGeometry): {
	firstLine: number;
	left: number;
	right: number;
} {
	const left = geometry.marginLeft + geometry.indentLeft;
	return {
		firstLine: left + geometry.firstLine,
		left,
		right: geometry.pageWidth - geometry.marginRight - geometry.indentRight,
	};
}

export type RulerMarker =
	| 'first-line'
	| 'left'
	| 'right'
	| 'margin-left'
	| 'margin-right'
	| `tab-${number}`;

export type RulerChange = Partial<
	Pick<ParagraphFormat, 'leftInches' | 'rightInches' | 'special' | 'specialInches'>
> & {
	marginLeftInches?: number;
	marginRightInches?: number;
	tabStop?: { index: number; positionInches: number };
};

const MIN_BODY_WIDTH = PX_PER_INCH / 2;

/** The paragraph, tab-stop or margin fields a marker dragged to `x` (px from the page's left edge) changes. */
export function markerChange(marker: RulerMarker, x: number, geometry: RulerGeometry): RulerChange {
	const snap = (px: number) => Math.round(px / SNAP_PX) * SNAP_PX;
	const inches = (px: number) => Math.round((px / PX_PER_INCH) * 1000) / 1000;
	if (marker.startsWith('tab-')) {
		const index = Number(marker.slice(4));
		const max = Math.max(0, geometry.pageWidth - geometry.marginLeft - geometry.marginRight);
		const pos = Math.min(Math.max(snap(x - geometry.marginLeft), 0), max);
		return { tabStop: { index, positionInches: inches(pos) } };
	}
	if (marker === 'margin-left') {
		const max = Math.max(0, geometry.pageWidth - geometry.marginRight - MIN_BODY_WIDTH);
		const margin = Math.min(Math.max(snap(x), 0), max);
		return { marginLeftInches: inches(margin) };
	}
	if (marker === 'margin-right') {
		const max = Math.max(0, geometry.pageWidth - geometry.marginLeft - MIN_BODY_WIDTH);
		const margin = Math.min(Math.max(snap(geometry.pageWidth - x), 0), max);
		return { marginRightInches: inches(margin) };
	}
	const positions = markerPositions(geometry);
	if (marker === 'right') {
		const edge = geometry.pageWidth - geometry.marginRight;
		const indent = Math.min(Math.max(snap(edge - x), 0), edge - positions.left - SNAP_PX);
		return { rightInches: inches(indent) };
	}
	if (marker === 'left') {
		// Like Word's left-indent marker, the first-line offset travels with it.
		const limit = geometry.pageWidth - geometry.marginRight - geometry.indentRight - SNAP_PX;
		const indent = Math.min(
			Math.max(snap(x - geometry.marginLeft), 0),
			limit - geometry.marginLeft,
		);
		return { leftInches: inches(indent) };
	}
	const offset = snap(x - positions.left);
	const first = Math.max(offset, -positions.left);
	return {
		special: first > 0 ? 'firstLine' : first < 0 ? 'hanging' : 'none',
		specialInches: inches(Math.abs(first)),
	};
}

const SNAP_PX = PX_PER_INCH / 16;
const geometries = new WeakMap<HTMLElement, RulerGeometry>();

/** The geometry a marker dragged to `x` would produce, for the live preview. */
function previewGeometry(marker: RulerMarker, x: number, geometry: RulerGeometry): RulerGeometry {
	const preview = markerChange(marker, x, geometry);
	const shifted = { ...geometry };
	if (preview.marginLeftInches !== undefined)
		shifted.marginLeft = preview.marginLeftInches * PX_PER_INCH;
	if (preview.marginRightInches !== undefined)
		shifted.marginRight = preview.marginRightInches * PX_PER_INCH;
	if (preview.tabStop && geometry.tabStops) {
		shifted.tabStops = geometry.tabStops.map((stop, idx) =>
			idx === preview.tabStop!.index
				? { ...stop, position: preview.tabStop!.positionInches * PX_PER_INCH }
				: stop,
		);
	}
	if (preview.leftInches !== undefined) shifted.indentLeft = preview.leftInches * PX_PER_INCH;
	if (preview.rightInches !== undefined) shifted.indentRight = preview.rightInches * PX_PER_INCH;
	if (preview.special)
		shifted.firstLine =
			(preview.special === 'hanging' ? -1 : 1) * (preview.specialInches ?? 0) * PX_PER_INCH;
	return shifted;
}

type RulerElement = HTMLElement &
	Pick<
		OfficeUiRuler,
		| 'extent'
		| 'marginStart'
		| 'marginEnd'
		| 'zoom'
		| 'origin'
		| 'label'
		| 'labelsWithinMargins'
		| 'markers'
		| 'bands'
	>;

function paintMarkers(ruler: RulerElement, geometry: RulerGeometry): void {
	const positions = markerPositions(geometry);
	const tabs = (geometry.tabStops ?? []).map((stop, index) => ({
		name: `tab-${index}`,
		position: geometry.marginLeft + stop.position,
		edge: 'tab' as const,
	}));
	ruler.markers = [
		{ name: 'margin-left', position: geometry.marginLeft, edge: 'margin' },
		{
			name: 'margin-right',
			position: geometry.pageWidth - geometry.marginRight,
			edge: 'margin',
		},
		...tabs,
		{ name: 'first-line', position: positions.firstLine, edge: 'top' },
		{ name: 'left', position: positions.left },
		{ name: 'right', position: positions.right },
	];
}

/**
 * Word's horizontal ruler above the page, on the shared `office-ui-ruler`: inch ticks counted
 * from the left margin, the margins shaded, and draggable markers for the page's left and right
 * margins as well as the current paragraph's first-line, left and right indents. Dragging snaps
 * to sixteenths of an inch and applies as one undoable step on release (`onChange`). Tab stops
 * are not draggable.
 */
export function createRuler(onChange?: (change: RulerChange) => void): HTMLElement {
	// Register the element here, like every other shared element the editor creates: without it the
	// ruler is an unknown inline element with no markers.
	defineRuler();
	const ruler = document.createElement('office-ui-ruler') as RulerElement;
	ruler.className = 'dve-ruler';
	ruler.label = 'Ruler';
	ruler.labelsWithinMargins = true;
	const detail = (event: Event) => (event as CustomEvent<RulerMarkerEventDetail>).detail;
	const marker = (event: Event) => detail(event).name as RulerMarker;
	ruler.addEventListener('ruler-marker-move', (event) => {
		const geometry = geometries.get(ruler);
		if (!geometry) return;
		const preview = previewGeometry(marker(event), detail(event).position, geometry);
		ruler.origin = preview.marginLeft;
		ruler.marginStart = preview.marginLeft;
		ruler.marginEnd = preview.marginRight;
		paintMarkers(ruler, preview);
	});
	ruler.addEventListener('ruler-marker-commit', (event) => {
		const geometry = geometries.get(ruler);
		if (geometry) onChange?.(markerChange(marker(event), detail(event).position, geometry));
	});
	ruler.addEventListener('ruler-marker-cancel', () => onChange?.({}));
	return ruler;
}

/** Everything the vertical ruler draws, in CSS pixels at 100% zoom (96 per inch). */
export interface VerticalRulerGeometry {
	pageHeight: number;
	marginTop: number;
	marginBottom: number;
}

export type VerticalRulerMarker = 'margin-top' | 'margin-bottom';

export interface VerticalRulerChange {
	marginTopInches?: number;
	marginBottomInches?: number;
}

/** The top or bottom page margin a vertical marker dragged to `y` (px from page top) changes. */
export function verticalMarkerChange(
	marker: VerticalRulerMarker,
	y: number,
	geometry: VerticalRulerGeometry,
): VerticalRulerChange {
	const snap = (px: number) => Math.round(px / SNAP_PX) * SNAP_PX;
	const inches = (px: number) => Math.round((px / PX_PER_INCH) * 1000) / 1000;
	if (marker === 'margin-top') {
		const max = Math.max(0, geometry.pageHeight - geometry.marginBottom - MIN_BODY_WIDTH);
		const margin = Math.min(Math.max(snap(y), 0), max);
		return { marginTopInches: inches(margin) };
	}
	const max = Math.max(0, geometry.pageHeight - geometry.marginTop - MIN_BODY_WIDTH);
	const margin = Math.min(Math.max(snap(geometry.pageHeight - y), 0), max);
	return { marginBottomInches: inches(margin) };
}

const verticalGeometries = new WeakMap<HTMLElement, VerticalRulerGeometry>();

function paintVerticalMarkers(ruler: RulerElement, geometry: VerticalRulerGeometry): void {
	ruler.markers = [
		{ name: 'margin-top', position: geometry.marginTop, edge: 'margin' },
		{
			name: 'margin-bottom',
			position: geometry.pageHeight - geometry.marginBottom,
			edge: 'margin',
		},
	];
}

/**
 * Word's vertical ruler in Print Layout, on the shared `office-ui-ruler` (`orientation="vertical"`):
 * inch ticks counted from the top margin, top and bottom margins shaded, and draggable top and
 * bottom margin edges snapped to sixteenths of an inch.
 */
export function createVerticalRuler(onChange?: (change: VerticalRulerChange) => void): HTMLElement {
	defineRuler();
	const ruler = document.createElement('office-ui-ruler') as RulerElement & { orientation: string };
	ruler.orientation = 'vertical';
	ruler.className = 'dve-vertical-ruler';
	ruler.label = 'Vertical ruler';
	ruler.labelsWithinMargins = true;
	const detail = (event: Event) => (event as CustomEvent<RulerMarkerEventDetail>).detail;
	const marker = (event: Event) => detail(event).name as VerticalRulerMarker;
	ruler.addEventListener('ruler-marker-move', (event) => {
		const geometry = verticalGeometries.get(ruler);
		if (!geometry) return;
		const preview = verticalMarkerChange(marker(event), detail(event).position, geometry);
		const next: VerticalRulerGeometry = {
			pageHeight: geometry.pageHeight,
			marginTop:
				preview.marginTopInches !== undefined
					? preview.marginTopInches * PX_PER_INCH
					: geometry.marginTop,
			marginBottom:
				preview.marginBottomInches !== undefined
					? preview.marginBottomInches * PX_PER_INCH
					: geometry.marginBottom,
		};
		ruler.origin = next.marginTop;
		ruler.marginStart = next.marginTop;
		ruler.marginEnd = next.marginBottom;
		paintVerticalMarkers(ruler, next);
	});
	ruler.addEventListener('ruler-marker-commit', (event) => {
		const geometry = verticalGeometries.get(ruler);
		if (geometry) onChange?.(verticalMarkerChange(marker(event), detail(event).position, geometry));
	});
	ruler.addEventListener('ruler-marker-cancel', () => onChange?.({}));
	return ruler;
}

/** Positions the vertical ruler's parts for `geometry`; `zoom` matches the page's CSS zoom. */
export function updateVerticalRuler(
	ruler: HTMLElement,
	geometry: VerticalRulerGeometry,
	zoom: number,
): void {
	const element = ruler as RulerElement;
	verticalGeometries.set(ruler, geometry);
	element.extent = geometry.pageHeight;
	element.zoom = zoom;
	element.origin = geometry.marginTop;
	element.marginStart = geometry.marginTop;
	element.marginEnd = geometry.marginBottom;
	paintVerticalMarkers(element, geometry);
}

/** Positions the ruler's parts for `geometry`; `zoom` matches the page's CSS zoom. */
export function updateRuler(ruler: HTMLElement, geometry: RulerGeometry, zoom: number): void {
	const element = ruler as RulerElement;
	geometries.set(ruler, geometry);
	element.extent = geometry.pageWidth;
	element.zoom = zoom;
	element.origin = geometry.marginLeft;
	element.marginStart = geometry.marginLeft;
	element.marginEnd = geometry.marginRight;
	element.bands = geometry.bands ?? [];
	paintMarkers(element, geometry);
}
