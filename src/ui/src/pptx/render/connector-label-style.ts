/**
 * The styles of a connector's text label, drawn as HTML centred over the connector. Every
 * binding maps these onto its own template: React and Vue as objects, Svelte and Angular as the
 * text of a `style` attribute (`styleToString`, `declarationsText`). Fonts go through the chain
 * the shape text uses, which also quotes the name.
 *
 * @module render/connector-label-style
 */
import { cssPaint } from 'ooxml-core/color';
import type { TextStyle } from 'ooxml-core/pptx';
import { getSubstituteFontFamily } from 'ooxml-core/pptx';
import { finiteNumberText } from 'ooxml-core/units';

type Align = NonNullable<TextStyle['align']>;

export type ConnectorLabelContainerStyle = {
	textAlign: Exclude<Align, 'justLow' | 'dist' | 'thaiDist'>;
};

export type ConnectorLabelTextStyle = {
	fontFamily: string;
	fontSize?: string;
	color: string;
	fontWeight: 'bold' | 'normal';
	fontStyle: 'italic' | 'normal';
	textDecoration: 'underline' | 'none';
};

function family(name: string | undefined): string {
	return typeof name === 'string' && name ? getSubstituteFontFamily(name) : 'inherit';
}

/** A size in CSS pixels, which is what the model holds; `undefined` for none. */
function pixels(size: number | undefined): string | undefined {
	const text = finiteNumberText(size);
	return Number(text) > 0 ? `${text}px` : undefined;
}

/** Container alignment: the justify variants collapse to `justify`, and the default is centred. */
export function connectorLabelContainerStyle(
	align: Align | undefined,
): ConnectorLabelContainerStyle {
	return {
		textAlign:
			align === 'justLow' || align === 'dist' || align === 'thaiDist'
				? 'justify'
				: (align ?? 'center'),
	};
}

/** The label's block: the paragraph's font, 10px and black where it sets none. */
export function connectorLabelBlockStyle(
	textStyle: TextStyle | undefined,
): ConnectorLabelTextStyle {
	return {
		fontFamily: family(textStyle?.fontFamily),
		fontSize: pixels(textStyle?.fontSize) ?? '10px',
		color: cssPaint(textStyle?.color) ?? '#000000',
		fontWeight: textStyle?.bold ? 'bold' : 'normal',
		fontStyle: textStyle?.italic ? 'italic' : 'normal',
		textDecoration: textStyle?.underline ? 'underline' : 'none',
	};
}

/** One run of the label, falling back to the paragraph's style. */
export function connectorLabelSegmentStyle(
	segment: { readonly style?: TextStyle | undefined },
	textStyle: TextStyle | undefined,
): ConnectorLabelTextStyle {
	const run = segment.style;
	const fontSize = pixels(run?.fontSize);
	return {
		fontFamily: family(run?.fontFamily ?? textStyle?.fontFamily),
		...(fontSize ? { fontSize } : {}),
		color: cssPaint(run?.color) ?? cssPaint(textStyle?.color) ?? '#000000',
		fontWeight: run?.bold || textStyle?.bold ? 'bold' : 'normal',
		fontStyle: run?.italic || textStyle?.italic ? 'italic' : 'normal',
		textDecoration: run?.underline ? 'underline' : 'none',
	};
}
