/**
 * What a shape is filled with, by its style label. A diagram's palette only colours the item roles
 * (`node0` to `node4`); the other labels have a fill of their own in the colour definition, and
 * `revTx` and the one-dimensional transitions have none in the quick style (`a:fillRef idx="0"`).
 * The colours are the diagram's own definition's when it has the label. Without one they are those
 * of the default definition (`colors/accent1_2`), whose accent is the palette's colour here and
 * whose light colour is the theme's. Which labels are filled, and how far one sees through them,
 * is the default definitions' (`quickstyle/simple1` too); the other built-in sets agree on it.
 */
import { blendColorOntoWhite, normalizeHexColor } from '../../color/color-primitives';
import { contrastTextColor } from '../../color/contrast';
import { mixHex } from '../../drawingml/picture-adjust-catalog';
import type { RenderedRectNode } from '../layout/smartart-layout-types';
import type { DiagramRoleColorList } from '../model';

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

/** What the diagram and its theme say about colours. */
export interface LabelColors {
	/** The colour lists of the diagram's own colour definition, by style label. */
	roles?: Readonly<Record<string, DiagramRoleColorList>> | undefined;
	/** The theme's light colour (`lt1`), the page's too; white when it is not known. */
	light?: string | undefined;
}

/** The paint of a shape labelled `label` whose palette colour is `accent`; empty for an item role. */
export type LabelPainter = (label: string | undefined, accent: string) => Partial<Paint>;

/** A painter for one drawing: a list of several colours goes round the shapes of its label. */
export function labelPainter({ roles, light }: LabelColors = {}): LabelPainter {
	const page = normalizeHexColor(light, '#FFFFFF');
	const painted = new Map<string, number>();
	return (label, accent) => {
		const role = label ? labelFill(label) : undefined;
		if (!label || !role) return {};
		const index = painted.get(label) ?? 0;
		painted.set(label, index + 1);
		// A label name comes from the file, so `constructor` is not a role.
		const own = roles && Object.hasOwn(roles, label) ? roles[label] : undefined;
		const pick = (colors: readonly string[] | undefined): string | undefined =>
			colors?.[index % colors.length];
		const words = pick(own?.textFill);
		const outline = role.outlined ? { stroke: pick(own?.line) ?? accent, strokeWidth: 1 } : {};
		if (role.kind === 'none') {
			return { fill: 'none', ...outline, ...(words && { fontColor: words }) };
		}
		const fill =
			pick(own?.fill) ?? (role.kind === 'light' ? page : blendColorOntoWhite(accent, role.tint));
		return {
			fill,
			...(role.alpha !== undefined ? { fillOpacity: role.alpha } : {}),
			...outline,
			fontColor: words ?? contrastTextColor(mixHex(fill, page, 1 - (role.alpha ?? 1)), '#000000'),
		};
	};
}
