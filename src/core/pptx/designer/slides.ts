/** Slides for the designer's tests, as the parser gives them. */
import type { PptxElement, TextSegment } from '../core/types';
import type { DesignInput } from './types';

export const THEME = {
	dk1: '#000000',
	lt1: '#FFFFFF',
	dk2: '#44546A',
	lt2: '#E7E6E6',
	accent1: '#4472C4',
	accent2: '#ED7D31',
	accent3: '#A5A5A5',
	accent4: '#FFC000',
	accent5: '#5B9BD5',
	accent6: '#70AD47',
	bg1: '#FFFFFF',
	tx1: '#000000',
	bg2: '#E7E6E6',
	tx2: '#44546A',
};

interface TextOptions {
	fontSize?: number;
	color?: string;
	placeholder?: string;
	levels?: readonly number[];
	isNumbered?: boolean;
}

export function text(id: string, lines: readonly string[], options: TextOptions = {}): PptxElement {
	const { fontSize = 28, color = '#000000', placeholder, levels, isNumbered } = options;
	const style = { fontSize, color };
	const textSegments = lines.flatMap((line, index): TextSegment[] => [
		...(index > 0 ? [{ text: '\n', style }] : []),
		...(lines.length > 1 && placeholder === 'body'
			? [
					{
						text: isNumbered ? `${index + 1}. ` : '\u2022 ',
						style,
						bulletInfo: isNumbered
							? { autoNumType: 'arabicPeriod', paragraphIndex: index }
							: { char: '\u2022' },
					},
				]
			: []),
		{ text: line, style, ...(levels?.[index] && { paragraphLevel: levels[index] }) },
	]);
	return {
		type: 'text',
		id,
		x: 100,
		y: id === 'title' ? 60 : 220,
		width: 1080,
		height: id === 'title' ? 120 : 400,
		text: lines.join('\n'),
		textStyle: { fontSize, color },
		textSegments,
		...(placeholder !== undefined && { placeholderType: placeholder }),
	};
}

export const title = (words = 'Growth in every region'): PptxElement =>
	text('title', [words], { fontSize: 48, placeholder: 'title' });

export const body = (lines: readonly string[], options: TextOptions = {}): PptxElement =>
	text('body', lines, { placeholder: 'body', ...options });

export function picture(id: string, width = 600, height = 400): PptxElement {
	return {
		type: 'picture',
		id,
		x: 300,
		y: 220 + Number(id.replace(/\D/gu, '') || 0) * 10,
		width,
		height,
		altText: `Picture ${id}`,
		imagePath: `ppt/media/${id}.png`,
	};
}

export const footer = (): PptxElement => ({
	...text('number', ['7'], { fontSize: 16, placeholder: 'sldnum' }),
	x: 900,
	y: 667,
	width: 290,
	height: 38,
});

export function slide(elements: PptxElement[], rest: Partial<DesignInput> = {}): DesignInput {
	return { slide: { elements }, width: 1280, height: 720, themeColorMap: THEME, ...rest };
}
