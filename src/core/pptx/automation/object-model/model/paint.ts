/** Fill and outline of a shape, and the fill of a table cell. */
import type { PptxTableCell, ShapeStyle, StrokeDashType } from '../../../index';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import { invalid } from '../errors';
import type { PropertyMember } from '../runtime/object-types';
import { EnumMap, booleanValue, colorValue, numberValue } from '../runtime/values';

export interface FillTarget {
	type(): string;
	color(): string;
	transparency(): number | null;
	setColor(color: string): void;
	setTransparency(value: number): void;
	clear(): void;
}

/** A style that a read leaves absent and the first write creates. */
export interface StyleHolder<S> {
	readonly style: Readonly<S>;
	edit(): S;
}

export const styleHolder = <S extends object>(owner: {
	style?: S | undefined;
}): StyleHolder<S> => ({
	get style() {
		return owner.style ?? ({} as S);
	},
	edit: () => (owner.style ??= {} as S),
});

const hidden = (color: string | undefined) => !color || color === 'transparent';

/** `#RRGGBB` of a stored colour, empty for none. */
export const shownColor = (color: string | undefined): string =>
	hidden(color) ? '' : (color ?? '').toUpperCase();

export function shapeFill(holder: StyleHolder<ShapeStyle>): FillTarget {
	const type = () => {
		const { style } = holder;
		if (style.useBackgroundFill) return 'SlideBackground';
		if (style.fillMode === 'gradient') return 'Gradient';
		if (style.fillMode === 'pattern') return 'Pattern';
		if (style.fillMode === 'image') return 'PictureAndTexture';
		return style.fillMode === 'none' || hidden(style.fillColor) ? 'NoFill' : 'Solid';
	};
	return {
		type,
		color: () => (type() === 'Solid' ? shownColor(holder.style.fillColor) : ''),
		transparency: () => (type() === 'Solid' ? 1 - (holder.style.fillOpacity ?? 1) : null),
		setColor: (color) =>
			void Object.assign(holder.edit(), {
				fillMode: 'solid',
				fillColor: color,
				fillColorRef: undefined,
				useBackgroundFill: undefined,
			}),
		setTransparency: (value) => {
			if (type() !== 'Solid') throw invalid('Only a solid fill has one transparency');
			holder.edit().fillOpacity = 1 - value;
		},
		clear: () =>
			void Object.assign(holder.edit(), {
				fillMode: 'none',
				fillColor: 'transparent',
				fillColorRef: undefined,
				useBackgroundFill: undefined,
			}),
	};
}

export function cellFill(cell: PptxTableCell): FillTarget {
	const holder = styleHolder(cell);
	const type = () => {
		const { style } = holder;
		if (style.fillMode === 'gradient') return 'Gradient';
		if (style.fillMode === 'pattern') return 'Pattern';
		if (style.fillMode === 'image') return 'PictureAndTexture';
		return style.fillMode === 'none' || hidden(style.backgroundColor) ? 'NoFill' : 'Solid';
	};
	return {
		type,
		color: () => (type() === 'Solid' ? shownColor(holder.style.backgroundColor) : ''),
		transparency: () => null,
		setColor: (color) =>
			void Object.assign(holder.edit(), {
				fillMode: 'solid',
				backgroundColor: color,
				backgroundColorRef: undefined,
				backgroundColorXml: undefined,
			}),
		setTransparency: () => {
			throw invalid('The transparency of a cell fill cannot be set by this object model');
		},
		clear: () =>
			void Object.assign(holder.edit(), {
				fillMode: 'none',
				backgroundColor: undefined,
				backgroundColorRef: undefined,
				backgroundColorXml: undefined,
			}),
	};
}

export const FILL_PROPERTIES: Record<string, PropertyMember<FillTarget>> = {
	foregroundColor: {
		get: (fill) => fill.color(),
		set: (fill, value) => fill.setColor(colorValue(value)),
	},
	transparency: {
		get: (fill) => fill.transparency(),
		set: (fill, value) => fill.setTransparency(numberValue(value, 0, 1)),
	},
	type: { get: (fill) => fill.type() },
};

/**
 * Stored dashes by the public names; the first name of a stored dash is the one read back. Round
 * and square dots are the system dashes, as in the dash menus of the editors.
 */
export const DASH_STYLES = new EnumMap<Exclude<StrokeDashType, 'custom'>>({
	Solid: 'solid',
	Dash: 'dash',
	DashDot: 'dashDot',
	LongDash: 'lgDash',
	LongDashDot: 'lgDashDot',
	LongDashDotDot: 'lgDashDotDot',
	RoundDot: 'sysDot',
	SquareDot: 'sysDash',
	SystemDash: 'sysDash',
	SystemDashDot: 'sysDashDot',
	SystemDot: 'sysDot',
	DashDotDot: 'sysDashDotDot',
});

const LINE_STYLES = new EnumMap<NonNullable<ShapeStyle['compoundLine']>>({
	Single: 'sng',
	ThinThin: 'dbl',
	ThickThin: 'thickThin',
	ThinThick: 'thinThick',
	ThickBetweenThin: 'tri',
});

const lineVisible = (style: ShapeStyle) =>
	style.strokeFillMode !== 'none' && !hidden(style.strokeColor) && style.strokeWidth !== 0;

/** A line that had none becomes a visible one: black and 1 point unless it kept its own. */
function showLine(style: ShapeStyle): void {
	if (lineVisible(style)) return;
	style.strokeFillMode = 'solid';
	if (hidden(style.strokeColor)) style.strokeColor = '#000000';
	if (!style.strokeWidth) style.strokeWidth = pointsToPixels(1);
}

export const LINE_PROPERTIES: Record<string, PropertyMember<StyleHolder<ShapeStyle>>> = {
	color: {
		get: ({ style }) => (lineVisible(style) ? shownColor(style.strokeColor) : ''),
		set: (holder, value) => {
			const color = colorValue(value);
			showLine(holder.edit());
			Object.assign(holder.edit(), {
				strokeFillMode: 'solid',
				strokeColor: color,
				strokeColorRef: undefined,
			});
		},
	},
	dashStyle: {
		get: ({ style }) => (lineVisible(style) ? DASH_STYLES.name(style.strokeDash ?? 'solid') : null),
		set: (holder, value) => {
			holder.edit().strokeDash = DASH_STYLES.stored(value);
		},
	},
	style: {
		get: ({ style }) => (lineVisible(style) ? LINE_STYLES.name(style.compoundLine ?? 'sng') : null),
		set: (holder, value) => {
			holder.edit().compoundLine = LINE_STYLES.stored(value);
		},
	},
	transparency: {
		get: ({ style }) => (lineVisible(style) ? 1 - (style.strokeOpacity ?? 1) : null),
		set: (holder, value) => {
			holder.edit().strokeOpacity = 1 - numberValue(value, 0, 1);
		},
	},
	visible: {
		get: ({ style }) => lineVisible(style),
		set: (holder, value) => {
			if (booleanValue(value)) showLine(holder.edit());
			else
				Object.assign(holder.edit(), {
					strokeFillMode: 'none',
					strokeColor: 'transparent',
					strokeColorRef: undefined,
					strokeWidth: 0,
				});
		},
	},
	weight: {
		get: ({ style }) => (lineVisible(style) ? pixelsToPoints(style.strokeWidth ?? 1) : null),
		set: (holder, value) => {
			holder.edit().strokeWidth = pointsToPixels(numberValue(value, 0, 1584));
		},
	},
};
