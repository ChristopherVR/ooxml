// Its own module: only the deck export needs it, which is loaded on demand.
import type { TextStyle } from '../core/types/text';

const HEX_COLOR = /^#[0-9a-f]{3,8}$/iu;

/**
 * The run's underline and strike as a browser draws them (`text-decoration`), when it is more than
 * the plain line every SVG reader knows from the attribute.
 */
export function svgDecorationStyle(style: TextStyle, underline: boolean): string | undefined {
	const authored = underline ? (style.underlineStyle ?? 'sng') : 'none';
	const strike = style.strikethrough === true;
	const double = strike && style.strikeType === 'dblStrike';
	const line = authored.startsWith('wavy')
		? 'wavy'
		: authored === 'dbl'
			? 'double'
			: authored.startsWith('dotted')
				? 'dotted'
				: /dash/iu.test(authored)
					? 'dashed'
					: undefined;
	const heavy = /heavy/iu.test(authored);
	const color =
		underline && style.underlineColor && HEX_COLOR.test(style.underlineColor)
			? style.underlineColor
			: undefined;
	if (!line && !heavy && !color && !double) return undefined;
	const lines = [underline && 'underline', strike && 'line-through'].filter(Boolean).join(' ');
	// One run has one line style: an underline's own wins over a double strike.
	return [
		`text-decoration-line:${lines}`,
		(line ?? double) && `text-decoration-style:${line ?? 'double'}`,
		color && `text-decoration-color:${color}`,
		heavy && 'text-decoration-thickness:0.12em',
	]
		.filter(Boolean)
		.join(';');
}
