import { getSubstituteFontFamily } from 'ooxml-core/pptx';
import type { TextStyle } from 'ooxml-core/pptx';
import { cssDeclarationValue } from 'ooxml-core/text';
import { describe, expect, it } from 'vitest';

import {
	connectorLabelBlockStyle,
	connectorLabelContainerStyle,
	connectorLabelSegmentStyle,
} from './connector-label-style';

describe('connector label styles', () => {
	it('centres a label and collapses the justify variants', () => {
		expect(connectorLabelContainerStyle(undefined)).toStrictEqual({ textAlign: 'center' });
		expect(connectorLabelContainerStyle('right')).toStrictEqual({ textAlign: 'right' });
		for (const align of ['justLow', 'dist', 'thaiDist'] as const) {
			expect(connectorLabelContainerStyle(align)).toStrictEqual({ textAlign: 'justify' });
		}
	});

	it('centres a label whose alignment is no alignment', () => {
		for (const align of ['start', 'url("a")', 'url("a)b;c")', '', 7, {}, 'constructor']) {
			expect(connectorLabelContainerStyle(align as unknown as TextStyle['align'])).toStrictEqual({
				textAlign: 'center',
			});
		}
	});

	it('gives the block the paragraph style, or the defaults of a label', () => {
		expect(connectorLabelBlockStyle(undefined)).toStrictEqual({
			fontFamily: 'inherit',
			fontSize: '10px',
			color: '#000000',
			fontWeight: 'normal',
			fontStyle: 'normal',
			textDecoration: 'none',
		});
		expect(
			connectorLabelBlockStyle({ fontFamily: 'Calibri', fontSize: 14.5, color: 'red', bold: true }),
		).toMatchObject({
			fontFamily: getSubstituteFontFamily('Calibri'),
			fontSize: '14.5px',
			color: 'red',
			fontWeight: 'bold',
		});
	});

	it('gives a run its own style over the paragraph', () => {
		const paragraph: TextStyle = { fontFamily: 'Arial', color: '#111111', italic: true };
		expect(connectorLabelSegmentStyle({}, paragraph)).toStrictEqual({
			fontFamily: getSubstituteFontFamily('Arial'),
			color: '#111111',
			fontWeight: 'normal',
			fontStyle: 'italic',
			textDecoration: 'none',
		});
		expect(
			connectorLabelSegmentStyle(
				{ style: { fontFamily: 'Georgia', fontSize: 9, color: '#222222', underline: true } },
				paragraph,
			),
		).toMatchObject({
			fontFamily: getSubstituteFontFamily('Georgia'),
			fontSize: '9px',
			color: '#222222',
			textDecoration: 'underline',
		});
	});

	it('keeps an unusual name one family, and falls back for what is no colour or size', () => {
		const style = {
			fontFamily: 'A, B; "C" (D',
			fontSize: '9px;position:fixed',
			color: 'url("https://pictures.test/a")',
		} as unknown as TextStyle;
		const block = connectorLabelBlockStyle(style);
		expect(block.fontFamily.startsWith('"A, B; C (D"')).toBe(true);
		expect(block.fontSize).toBe('10px');
		expect(block.color).toBe('#000000');
		const run = connectorLabelSegmentStyle({ style }, { color: '#333333' });
		expect(run.color).toBe('#333333');
		expect(run).not.toHaveProperty('fontSize');
		for (const value of Object.values({ ...block, ...run })) {
			expect(cssDeclarationValue(value)).toBe(value);
		}
	});
});
