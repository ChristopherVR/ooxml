import {
	PRESENTER_MIRROR_LAYER_STYLE,
	PRESENTER_MIRROR_PATH,
	PRESENTER_MIRROR_SVG,
	presenterInkMirror,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';

/**
 * The presenter's ink and laser, mirrored from the session snapshot. Mount it
 * INSIDE the box the slide is drawn in: the snapshot carries fractions of the
 * slide, so a layer over a letterboxed display would put them beside the
 * content they mark. Geometry, widths and stacking are the shared
 * `presenterInkMirror` every binding maps.
 */
export function PresentationInkMirror({ snapshot }: { snapshot: PresentationSnapshot }) {
	const mirror = presenterInkMirror(snapshot);
	if (mirror.paths.length === 0 && !mirror.laser) {
		return null;
	}
	return (
		<div data-pptx-ink-mirror style={PRESENTER_MIRROR_LAYER_STYLE}>
			{mirror.paths.length > 0 && (
				<svg
					style={PRESENTER_MIRROR_LAYER_STYLE}
					viewBox={PRESENTER_MIRROR_SVG.viewBox}
					preserveAspectRatio={PRESENTER_MIRROR_SVG.preserveAspectRatio}
					aria-hidden='true'
				>
					{mirror.paths.map((path) => (
						<path
							key={path.id}
							d={path.d}
							fill={PRESENTER_MIRROR_PATH.fill}
							stroke={path.stroke}
							strokeWidth={path.strokeWidth}
							vectorEffect={PRESENTER_MIRROR_PATH.vectorEffect}
							strokeLinecap={PRESENTER_MIRROR_PATH.strokeLinecap}
							strokeLinejoin={PRESENTER_MIRROR_PATH.strokeLinejoin}
							opacity={path.opacity}
						/>
					))}
				</svg>
			)}
			{mirror.laser && <span data-pptx-laser style={mirror.laser} />}
		</div>
	);
}
