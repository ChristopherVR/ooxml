/**
 * Presenter ink and laser mirrored onto another surface (the audience display,
 * and the presenter console's own current-slide pane), decided once for all
 * five bindings.
 *
 * The presenter session snapshot carries its ink strokes and its laser
 * position as FRACTIONS of the slide (0..1 on each axis), measured against the
 * rendered slide where the presenter draws. A mirror therefore has to be laid
 * over the slide's own rendered rectangle, never over the whole display: an
 * audience screen whose aspect differs from the deck's letterboxes the slide,
 * and fractions of the letterboxed display put the dot and the ink beside the
 * content they point at (the drift found after #1137). Every binding mounts the
 * mirror INSIDE its slide box for that reason.
 *
 * {@link presenterInkMirror} is the pure descriptor (paths in a stretched
 * `0 0 100 100` viewBox, drawn with a non-scaling stroke so a width stays in
 * screen pixels, plus the laser dot's style); {@link createPresenterInkInput} is
 * the presenter console's capture of pen, highlighter, eraser and laser input
 * into that snapshot, which React used to keep to itself (Vue, Svelte and
 * Angular armed the tools and then drew nothing, so their audience had nothing
 * to mirror).
 *
 * @module render/presenter-ink-mirror
 */
import { laserPointerDotStyle } from './annotation-overlay';
import type { LaserPointerDotStyle } from './annotation-overlay';
import {
	PRESENTATION_HIGHLIGHTER_OPACITY,
	PRESENTATION_HIGHLIGHTER_WIDTH,
	PRESENTATION_PEN_WIDTH,
} from './controller/presentation-ink-controller';
import { PRESENT_BLACKOUT_Z } from './presentation-blackboard';
import type {
	PresentationInkPoint,
	PresentationInkStroke,
	PresentationSnapshot,
} from './presentation-session-types';
import {
	appendPresentationInkPoint,
	erasePresentationInkAt,
	movePresenterPointer,
	presentationInkPath,
} from './presenter-console';

/**
 * Stacking level of the mirrored ink and laser: just above the blackout sheet
 * ({@link PRESENT_BLACKOUT_Z}), so ink drawn on a blanked screen (PowerPoint's
 * blackboard) stays visible to the room, and below the captions (77).
 */
export const PRESENTER_MIRROR_Z = PRESENT_BLACKOUT_Z + 1;

/**
 * Attributes of the mirror's `<svg>`: stroke points are fractions scaled by
 * {@link presentationInkPath} into a `0 0 100 100` box stretched over the
 * slide, so the box must not preserve its aspect ratio.
 */
export const PRESENTER_MIRROR_SVG = {
	viewBox: '0 0 100 100',
	preserveAspectRatio: 'none',
} as const;

/**
 * Inline style of the mirror's layer (the `<svg>`, and the box the laser dot is
 * placed in): it covers the slide box it is mounted in and never takes input.
 * camelCase keys, as {@link laserPointerDotStyle}.
 */
export type PresenterMirrorLayerStyle = {
	readonly position: 'absolute';
	readonly inset: '0';
	readonly width: '100%';
	readonly height: '100%';
	readonly zIndex: string;
	readonly pointerEvents: 'none';
	readonly overflow: 'visible';
};

export const PRESENTER_MIRROR_LAYER_STYLE: PresenterMirrorLayerStyle = {
	position: 'absolute',
	inset: '0',
	width: '100%',
	height: '100%',
	zIndex: String(PRESENTER_MIRROR_Z),
	pointerEvents: 'none',
	overflow: 'visible',
};

/** One mirrored stroke, ready to map onto a `<path>`. */
export interface PresenterInkMirrorPath {
	readonly id: string;
	/** Path data in the `0 0 100 100` viewBox. */
	readonly d: string;
	readonly stroke: string;
	/** Stroke width in CSS pixels (drawn with `vector-effect: non-scaling-stroke`). */
	readonly strokeWidth: number;
	readonly opacity: number;
}

/** Constant attributes of every mirrored `<path>`. */
export const PRESENTER_MIRROR_PATH = {
	fill: 'none',
	vectorEffect: 'non-scaling-stroke',
	strokeLinecap: 'round',
	strokeLinejoin: 'round',
} as const;

/** What a mirror draws for one snapshot. */
export interface PresenterInkMirror {
	/** The strokes on the snapshot's slide; empty while Ctrl+M hides the markup. */
	readonly paths: readonly PresenterInkMirrorPath[];
	/** The laser dot's style (placed by fraction of the slide box), or null. */
	readonly laser: LaserPointerDotStyle | null;
}

/** The ink and laser a mirror of `snapshot` draws over its slide box. */
export function presenterInkMirror(snapshot: PresentationSnapshot): PresenterInkMirror {
	const strokes =
		snapshot.inkMarkupVisible === false
			? []
			: (snapshot.inkStrokes ?? []).filter(
					(stroke) => stroke.slideIndex === snapshot.slideIndex && stroke.points.length > 0,
				);
	const pointer = snapshot.pointer;
	return {
		paths: strokes.map((stroke) => ({
			id: stroke.id,
			d: presentationInkPath(stroke.points),
			stroke: stroke.color,
			strokeWidth: stroke.width,
			opacity: stroke.tool === 'highlighter' ? PRESENTATION_HIGHLIGHTER_OPACITY : 1,
		})),
		laser:
			pointer?.tool === 'laser'
				? laserPointerDotStyle({ x: pointer.x ?? 0.5, y: pointer.y ?? 0.5 })
				: null,
	};
}

/** The rectangle a pointer is measured against (a `DOMRect` fits). */
export interface PresenterInkRect {
	readonly left: number;
	readonly top: number;
	readonly width: number;
	readonly height: number;
}

/**
 * A pointer position as fractions of the rendered slide `rect` (clamped to the
 * slide). Measure against the slide box itself, never the pane or window around
 * it, or a letterboxed slide skews every point.
 */
export function presenterInkPoint(
	pointer: { readonly clientX: number; readonly clientY: number },
	rect: PresenterInkRect,
): PresentationInkPoint {
	const clamp = (value: number): number => Math.min(1, Math.max(0, value));
	return {
		x: clamp((pointer.clientX - rect.left) / Math.max(rect.width, 1)),
		y: clamp((pointer.clientY - rect.top) / Math.max(rect.height, 1)),
	};
}

export interface PresenterInkInputDeps {
	/** The presenter session snapshot as it is now. */
	getSnapshot(): PresentationSnapshot;
	/** Merge a patch into the session snapshot (it is sent to the audience). */
	update(patch: Partial<PresentationSnapshot>): void;
	/** Stroke id factory; defaults to `crypto.randomUUID` or a sequence. */
	createId?(): string;
}

/** Pointer input of the presenter console's current-slide pane. */
export interface PresenterInkInput {
	/**
	 * Pointer down at `point` (slide fractions). Returns true when the press
	 * starts a stroke the binding should capture the pointer for.
	 */
	pointerDown(point: PresentationInkPoint): boolean;
	/** Pointer move; `buttons` is the event's `buttons` mask (1 = primary held). */
	pointerMove(point: PresentationInkPoint, buttons: number): void;
	/** Pointer up or cancel: ends the stroke. */
	pointerUp(): void;
}

let fallbackSequence = 0;
function defaultStrokeId(): string {
	const crypto = (globalThis as { crypto?: { randomUUID?: () => string } }).crypto;
	if (typeof crypto?.randomUUID === 'function') {
		return crypto.randomUUID();
	}
	fallbackSequence += 1;
	return `presenter-ink-${fallbackSequence}`;
}

/**
 * The presenter console's ink capture: the armed tool in the snapshot's
 * `pointer` decides what a press does. The pen and highlighter draw a stroke on
 * the snapshot's slide (the shared show widths), the eraser removes strokes
 * near the point, and the laser moves the mirrored dot. Every change goes
 * through `update`, so the audience display mirrors it.
 */
export function createPresenterInkInput(deps: PresenterInkInputDeps): PresenterInkInput {
	const createId = deps.createId ?? defaultStrokeId;
	let drawingId: string | null = null;
	// A binding hands the merged snapshot back on its next render, which can be
	// after several pointer events. Until the snapshot it reads changes, the
	// input works on its own merge of the patches it sent, so no point is lost.
	let pending: { base: PresentationSnapshot; merged: PresentationSnapshot } | null = null;
	const read = (): PresentationSnapshot => {
		const external = deps.getSnapshot();
		return pending?.base === external ? pending.merged : external;
	};
	const update = (patch: Partial<PresentationSnapshot>): void => {
		const external = deps.getSnapshot();
		pending = { base: external, merged: { ...read(), ...patch } };
		deps.update(patch);
	};

	const erase = (snapshot: PresentationSnapshot, point: PresentationInkPoint): void => {
		const strokes = snapshot.inkStrokes ?? [];
		const next = erasePresentationInkAt(strokes, snapshot.slideIndex, point);
		if (next.length !== strokes.length) {
			update({ inkStrokes: next });
		}
	};

	return {
		pointerDown(point) {
			const snapshot = read();
			const pointer = snapshot.pointer;
			if (!pointer || pointer.tool === 'none') {
				return false;
			}
			if (pointer.tool === 'laser') {
				update({ pointer: movePresenterPointer(pointer, point.x, point.y) });
				return false;
			}
			if (pointer.tool === 'eraser') {
				erase(snapshot, point);
				return false;
			}
			const stroke: PresentationInkStroke = {
				id: createId(),
				slideIndex: snapshot.slideIndex,
				tool: pointer.tool,
				color: pointer.color,
				width:
					pointer.tool === 'highlighter' ? PRESENTATION_HIGHLIGHTER_WIDTH : PRESENTATION_PEN_WIDTH,
				points: [point],
			};
			drawingId = stroke.id;
			update({ inkStrokes: [...(snapshot.inkStrokes ?? []), stroke] });
			return true;
		},
		pointerMove(point, buttons) {
			const snapshot = read();
			const pointer = snapshot.pointer;
			if (!pointer) {
				return;
			}
			if (pointer.tool === 'laser') {
				update({ pointer: movePresenterPointer(pointer, point.x, point.y) });
				return;
			}
			if (pointer.tool === 'eraser' && (buttons & 1) === 1) {
				erase(snapshot, point);
				return;
			}
			const id = drawingId;
			if (id !== null && (buttons & 1) === 1) {
				update({
					inkStrokes: (snapshot.inkStrokes ?? []).map((stroke) =>
						stroke.id === id ? appendPresentationInkPoint(stroke, point) : stroke,
					),
				});
			}
		},
		pointerUp() {
			drawingId = null;
		},
	};
}
