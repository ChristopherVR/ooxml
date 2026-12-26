import {
	captionBarPlacement,
	PRESENT_BLACKOUT_Z,
	PRESENTER_MIRROR_LAYER_STYLE,
	PRESENTER_MIRROR_PATH,
	PRESENTER_MIRROR_SVG,
	presenterInkMirror,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';

/**
 * Audience-facing show effects: blackout, the laser dot, ink strokes and the
 * live caption bar, painted straight onto the show container.
 *
 * These are what the ROOM sees, not what the presenter sees, which is why they
 * survived the presenter console being replaced by a real presenter view
 * (`viewer/presenter/*`): the console is the presenter's screen, this is the
 * mirror of the audience display's own overlay.
 *
 * The blackout and the caption cover the whole display, letterbox bars
 * included, so they go on `container`. The ink and the laser are fractions of
 * the SLIDE (shared `presenterInkMirror`), so they go in `slideBox`, the box the
 * slide is drawn in: on the whole display a letterboxed slide put them beside
 * the content they mark.
 *
 * @module viewer/presenter-console
 */

export function renderAudienceEffects(
	container: HTMLElement,
	snapshot: PresentationSnapshot,
	/** Local editing owns one ink overlay; only the remote audience paints a mirror. */
	local?: {
		slideArea: HTMLElement;
		/** Shown until there is a caption. */ listening?: string;
	},
	/** The box the slide is drawn in (the stage wrap), inside `container`. */
	slideBox?: HTMLElement,
): void {
	container.querySelectorAll('.pptxv-presenter-effect').forEach((node) => node.remove());
	slideBox?.querySelectorAll('.pptxv-presenter-effect').forEach((node) => node.remove());
	const add = (className: string, target = container) => {
		const el = container.ownerDocument.createElement('div');
		el.className = `pptxv-presenter-effect ${className}`;
		target.append(el);
		return el;
	};
	if (snapshot.blackout !== 'none') {
		const el = add('blank', local?.slideArea);
		// E2E contract: the blackout sheet, stacked at the shared blackout level
		// so the annotation overlay's blackboard z-index can beat it.
		el.setAttribute('data-pptx-blackout', '');
		Object.assign(el.style, {
			position: 'absolute',
			inset: '0',
			zIndex: String(PRESENT_BLACKOUT_Z),
			background: snapshot.blackout,
			// Decorative sheet only: PowerPoint still advances the show when the
			// presenter clicks a blanked screen, and the ink overlay (raised above
			// this while blanked) must keep receiving the presses that draw on the
			// "blackboard". A sheet that swallowed pointer input would strand the
			// show with no way to click past it.
			pointerEvents: 'none',
		});
	}
	if (!local) {
		renderInkMirror(slideBox ?? container, snapshot);
	}
	const caption = snapshot.caption || local?.listening;
	if (snapshot.subtitlesVisible && caption) {
		const el = add('caption', local?.slideArea);
		const isOverShowToolbar = local?.slideArea === container;
		el.textContent = caption;
		Object.assign(el.style, {
			position: 'absolute',
			zIndex: '77',
			left: '10%',
			right: '10%',
			bottom: isOverShowToolbar ? captionBarPlacement().bottom : '32px',
			padding: '12px 24px',
			borderRadius: '8px',
			background: '#000c',
			color: '#fff',
			textAlign: 'center',
			fontSize: '20px',
		});
	}
}

const SVG_NS = 'http://www.w3.org/2000/svg';

/** The presenter's ink and laser over the slide box (shared `presenterInkMirror`). */
function renderInkMirror(slideBox: HTMLElement, snapshot: PresentationSnapshot): void {
	const mirror = presenterInkMirror(snapshot);
	if (mirror.paths.length === 0 && !mirror.laser) {
		return;
	}
	const doc = slideBox.ownerDocument;
	const layer = doc.createElement('div');
	layer.className = 'pptxv-presenter-effect ink-mirror';
	layer.setAttribute('data-pptx-ink-mirror', '');
	Object.assign(layer.style, PRESENTER_MIRROR_LAYER_STYLE);
	if (mirror.paths.length > 0) {
		const svg = doc.createElementNS(SVG_NS, 'svg');
		svg.classList.add('ink');
		svg.setAttribute('viewBox', PRESENTER_MIRROR_SVG.viewBox);
		svg.setAttribute('preserveAspectRatio', PRESENTER_MIRROR_SVG.preserveAspectRatio);
		svg.setAttribute('aria-hidden', 'true');
		Object.assign(svg.style, PRESENTER_MIRROR_LAYER_STYLE);
		for (const stroke of mirror.paths) {
			const path = doc.createElementNS(SVG_NS, 'path');
			path.setAttribute('d', stroke.d);
			path.setAttribute('fill', PRESENTER_MIRROR_PATH.fill);
			path.setAttribute('stroke', stroke.stroke);
			path.setAttribute('stroke-width', String(stroke.strokeWidth));
			path.setAttribute('vector-effect', PRESENTER_MIRROR_PATH.vectorEffect);
			path.setAttribute('stroke-linecap', PRESENTER_MIRROR_PATH.strokeLinecap);
			path.setAttribute('stroke-linejoin', PRESENTER_MIRROR_PATH.strokeLinejoin);
			path.setAttribute('opacity', String(stroke.opacity));
			svg.appendChild(path);
		}
		layer.appendChild(svg);
	}
	if (mirror.laser) {
		const dot = doc.createElement('div');
		dot.className = 'laser';
		dot.setAttribute('data-pptx-laser', '');
		Object.assign(dot.style, mirror.laser);
		layer.appendChild(dot);
	}
	slideBox.appendChild(layer);
}
