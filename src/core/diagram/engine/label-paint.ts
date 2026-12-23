/**
 * What a shape is filled with, by its style label. A diagram's palette only colours the item roles
 * (`node0` to `node4`); the other labels have a fill of their own in the colour definition, and
 * `revTx` and the one-dimensional transitions have none in the quick style (`a:fillRef idx="0"`).
 * The figures are those of the default definitions (`colors/accent1_2`, `quickstyle/simple1`),
 * whose accent is the palette's colour here; the other built-in sets keep the same kinds.
 */
import { blendColorOntoWhite } from '../../color/color-primitives';
import { contrastTextColor } from '../../color/contrast';
import type { RenderedRectNode } from '../layout/smartart-layout-types';

interface LabelFill {
	/** `none`: unfilled; `light`: the light text-and-background colour; `accent`: the palette's. */
	kind: 'none' | 'light' | 'accent';
	/** `a:tint` of the accent, 0..1. */
	tint?: number;
	/** `a:alpha`, 0..1. */
	alpha?: number;
	/** The outline is the accent, which is all that shows of the shape or tells it from the page. */
	outlined?: boolean;
}

const NONE: LabelFill = { kind: 'none' };
const LINE: LabelFill = { kind: 'none', outlined: true };
const PANEL: LabelFill = { kind: 'light', alpha: 0.9, outlined: true };
const FOLLOW: LabelFill = { kind: 'accent', tint: 0.4, alpha: 0.9 };
const PICTURE: LabelFill = { kind: 'accent', tint: 0.5 };

function labelFill(label: string): LabelFill | undefined {
	if (label === 'revTx') return NONE;
	if (/^(?:sibTrans1D1|parChTrans1D[1-4])$/u.test(label)) return LINE;
	if (/^(?:fg|conFg|align|bg)Acc\d$/u.test(label)) return PANEL;
	if (label === 'trAlignAcc1') return { ...PANEL, alpha: 0.4 };
	if (/^solid(?:Fg|Align|Bg)Acc1$/u.test(label)) return { kind: 'light', outlined: true };
	if (/^(?:fg|align|bg)AccFollowNode1$/u.test(label)) return FOLLOW;
	if (/^(?:fg|align|bg)ImgPlace1$/u.test(label)) return PICTURE;
	if (label === 'vennNode1') return { kind: 'accent', alpha: 0.5 };
	if (label === 'bgShp') return { kind: 'accent', tint: 0.4 };
	if (label === 'fgShp') return { kind: 'accent', tint: 0.6 };
	if (label === 'trBgShp') return { kind: 'accent', tint: 0.5, alpha: 0.4 };
	return undefined;
}

type Paint = Pick<
	RenderedRectNode,
	'fill' | 'fillOpacity' | 'stroke' | 'strokeWidth' | 'fontColor'
>;

/** The paint of a shape labelled `label` whose palette colour is `accent`; empty for an item role. */
export function labelPaint(label: string | undefined, accent: string): Partial<Paint> {
	const role = label ? labelFill(label) : undefined;
	if (!role) return {};
	const outline = role.outlined ? { stroke: accent, strokeWidth: 1 } : {};
	if (role.kind === 'none') return { fill: 'none', ...outline };
	const fill = role.kind === 'light' ? '#FFFFFF' : blendColorOntoWhite(accent, role.tint);
	return {
		fill,
		...(role.alpha !== undefined ? { fillOpacity: role.alpha } : {}),
		...outline,
		fontColor: contrastTextColor(blendColorOntoWhite(fill, role.alpha), '#000000'),
	};
}
