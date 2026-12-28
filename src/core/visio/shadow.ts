import type { VisioShadow, VisioStyle } from './model';
import type { ThemeEffects } from './theme-effects';
import { number, type Cells, type Report } from './sheet';

const clamp = (value: number, limit: number) => Math.max(-limit, Math.min(limit, value));

/**
 * Saved shape shadow (Fill Format section): ShdwPattern, ShdwForegnd, ShdwForegndTrans and the
 * ShapeShdw type, offset, scale, angle and blur cells, as Visio 16 paints them
 * (`shadow-kinds-native.md`). Each cell can be `Themed` on its own: a formula that only decides
 * whether there is a shadow leaves its colour, transparency, offset and blur to the theme.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/shapeshdwtype-cell-fill-format-section
 */
export function shapeShadow(
	cells: Cells,
	color: (name: string, fallback: string) => string,
	report: Report,
	themed?: ThemeEffects,
	page?: Cells,
): VisioShadow | undefined {
	const isThemed = (name: string) => cells.get(name)?.value === 'Themed';
	const theme = themed?.shadow;
	if (isThemed('ShdwPattern')) {
		// A resolved theme effect style decides, including a style without a shadow.
		if (!themed) report('unsupported-theme-shadow', 'Theme-selected shadows are not rendered.');
		return theme;
	}
	const pattern = number(cells, 'ShdwPattern', 0, report);
	if (!pattern) return undefined;
	if (pattern !== 1)
		report('unsupported-shadow-pattern', `Shadow pattern ${pattern} is drawn as a solid shadow.`);
	if (!themed && isThemed('ShdwForegnd'))
		report(
			'unsupported-theme-shadow',
			'The theme of a shadow is not resolved; its default color and place are used.',
		);
	const value = (name: string, fromTheme: number | undefined, fallback: number) =>
		isThemed(name) ? (fromTheme ?? fallback) : number(cells, name, fallback, report);
	const hasOffset = cells.has('ShapeShdwOffsetX') && cells.has('ShapeShdwOffsetY');
	// A theme style without a shadow still places one that is on: right beneath the shape, unblurred.
	const type = value(
		'ShapeShdwType',
		themed && 1,
		hasOffset && !cells.has('ShapeShdwType') ? 1 : 0,
	);
	const onPage = page ?? new Map();
	// Any other type than these is painted as a plain one, that of the page included.
	const kind = type === 0 ? number(onPage, 'ShdwType', 1) : type;
	const inner = kind === 3;
	const size =
		type === 0 ? number(onPage, 'ShdwScaleFactor', 1) : value('ShapeShdwScaleFactor', 1, 1);
	const scale = Math.max(0, Math.min(2, size));
	const oblique =
		kind !== 2
			? undefined
			: type === 0
				? number(onPage, 'ShdwObliqueAngle', 0)
				: value('ShapeShdwObliqueAngle', 0, 0);
	// Nothing is left of a shadow without a size or one that lies flat.
	if (!inner && scale * Math.abs(Math.cos(oblique ?? 0)) < 1e-6) return undefined;
	report(
		'unverified-shadow',
		"Shadows are drawn as an offset, blurred copy and may differ from Microsoft Visio's rendering.",
	);
	const transparency = value('ShdwForegndTrans', theme && 1 - theme.opacity, 0);
	// Type 0 is the page's own shadow: its offset, never a blur (as Visio 16 paints it).
	const { offsetX, offsetY, blur } =
		type === 0
			? {
					offsetX: number(onPage, 'ShdwOffsetX', 0.125),
					offsetY: number(onPage, 'ShdwOffsetY', -0.125),
					blur: 0,
				}
			: {
					offsetX: value('ShapeShdwOffsetX', theme?.offsetX, 0),
					offsetY: value('ShapeShdwOffsetY', theme?.offsetY, 0),
					blur: value('ShapeShdwBlur', theme?.blur, 0),
				};
	if (inner && !offsetX && !offsetY && !blur) return undefined;
	return {
		color:
			themed && isThemed('ShdwForegnd')
				? (theme?.color ?? '#000000')
				: color('ShdwForegnd', '#000000'),
		opacity: Math.max(0, Math.min(1, 1 - transparency)),
		offsetX: clamp(offsetX, 1000),
		offsetY: clamp(offsetY, 1000),
		blur: Math.max(0, Math.min(10, blur)),
		...(inner
			? { inner }
			: {
					...(Math.abs(scale - 1) > 1e-9 && { scale }),
					...(oblique !== undefined && { oblique: oblique % (2 * Math.PI) }),
				}),
	};
}

/**
 * ShapeShdwShow, as Visio 16 paints it: a member of a group with value 1 casts no shadow. A group
 * with 1 or 2 casts the shadow of all it draws, its members' shadows included, where 0 leaves it
 * the shadow of its own geometry. The members' own shadows never depend on the group. A group that
 * hides what it draws itself (DisplayMode 0) casts none.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/shapeshdwshow-cell-fill-format-section
 */
export function shadowScope(
	style: VisioStyle,
	cells: Cells,
	isGroup: boolean,
	isMember: boolean,
): VisioStyle {
	if (!style.shadow) return style;
	const show = number(cells, 'ShapeShdwShow', 0);
	if ((show === 1 && isMember) || (isGroup && number(cells, 'DisplayMode', 2) === 0)) {
		const { shadow: _, ...rest } = style;
		return rest;
	}
	return isGroup && (show === 1 || show === 2)
		? { ...style, shadow: { ...style.shadow, group: true } }
		: style;
}

/**
 * How strongly a shape's fill and line cast its shadow. A fill casts as much as it covers, a clear
 * one nothing; the stops of a gradient fade its shadow by themselves (1 here). A line does the
 * same, except that Visio 16 paints the whole of an unblurred shadow under a line that is entirely
 * clear, unless its fill is clear too in part.
 */
export function visioShadowCast(style: VisioStyle): { fill: number; line: number } {
	const { fillForegroundOpacity: front = 1, fillBackgroundOpacity: back = 1 } = style;
	const fill = style.fillPattern ? (front + back) / 2 : style.fillGradient ? 1 : style.fillOpacity;
	const whole = !style.shadow?.blur && (style.fill === 'none' || fill === 1);
	return { fill, line: style.lineOpacity === 0 && whole ? 1 : style.lineOpacity };
}
