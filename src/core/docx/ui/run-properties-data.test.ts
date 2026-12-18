import type { DOMOutputSpec, Mark } from 'prosemirror-model';
import { describe, expect, it } from 'vitest';
import { characterBorderStyle } from './character-border';
import { hardBreakNodeSpec } from './break-note-schema';
import { runPropertiesFromData } from './run-properties-data';
import { runPropertiesMark } from './run-extra-mark';

const HOSTILE = '0;background:url(https://evil.test/x);';

/** The style of the span a pasted `data-run-props` draws. */
function pasted(props: unknown): string {
	const attrs = runPropertiesMark.parseDOM![0]!.getAttrs!({
		dataset: { runProps: JSON.stringify(props) },
	} as unknown as HTMLElement & string) as Record<string, unknown>;
	const dom = runPropertiesMark.toDOM!({ attrs } as unknown as Mark, true) as DOMOutputSpec &
		[string, { style?: string }];
	return dom[1].style ?? '';
}

describe('run properties read from HTML attributes', () => {
	it('keeps no field that is not of its kind, so none reaches CSS', () => {
		expect(pasted({ textBorder: { style: 'single', spacePoints: HOSTILE } })).toBe(
			'border:0.5pt solid currentColor',
		);
		for (const field of [
			...['fontSize', 'fontSizeComplexScript', 'characterSpacingTwips', 'positionHalfPoints'],
			...['textScalePercent', 'kerningHalfPoints', 'shadingFill', 'underlineColor', 'color'],
			...['emphasis', 'ligatures', 'underlineStyle', 'caps', 'textShadow', 'textGlow'],
		])
			expect(runPropertiesFromData(JSON.stringify({ [field]: HOSTILE })), field).toBeNull();
		expect(
			runPropertiesFromData('{"image":{"relId":"x"},"text":"y","__proto__":{"caps":true}}'),
		).toBe(null);
	});

	it('checks the properties of a pasted inline object too', () => {
		const read = hardBreakNodeSpec.parseDOM![0]!.getAttrs!;
		const format = (value: string) =>
			(
				read({ dataset: { runProperties: value } } as unknown as HTMLElement & string) as {
					format: string | null;
				}
			).format;
		expect(format(`{"fontSize":"1pt;background:url(https://evil.test/x)","caps":true}`)).toBe(
			'{"caps":true}',
		);
		expect(format('{not json')).toBeNull();
	});

	it('drops property XML that would make a save fail', () => {
		const good = '<w:rPr xmlns:w="urn:x"><w:b/></w:rPr>';
		expect(
			runPropertiesFromData(
				JSON.stringify({ sourceRunPropertiesXml: good, restoredRunPropertiesXml: '<w:rPr' }),
			),
		).toEqual({ sourceRunPropertiesXml: good });
	});

	it('keeps every property the editor itself copies', () => {
		const revision = { kind: 'formatChange', author: 'A', id: '3', date: '2026-01-01T00:00:00Z' };
		const props = {
			bold: false,
			caps: true,
			color: '#112233',
			colorTheme: { token: 'accent1', tint: 0.4 },
			fontSize: 10.5,
			fontFamilyEastAsia: 'MS Mincho',
			fontTheme: { ascii: 'minorHAnsi', cs: 'minor' },
			underlineStyle: 'wave',
			underlineColor: 'auto',
			characterSpacingTwips: -20,
			positionHalfPoints: -6,
			kerningHalfPoints: 0,
			textScalePercent: 150,
			fitText: { widthTwips: 900, id: -2044444 },
			emphasis: 'dot',
			eastAsianLayout: { id: 1, combine: true, combineBrackets: 'round' },
			ligatures: 'all',
			numForm: 'oldStyle',
			textShadow: { blurRad: 1, dist: 2, dir: 3 },
			textReflection: { blurRad: 1, dist: 2, endPos: 3, sy: -100000 },
			textBorder: { style: 'double', sizeEighthPoints: 4, spacePoints: 1, color: '#ff0000' },
			symbols: [{ offset: 0, length: 1, font: 'Wingdings', char: 'F0FE' }],
			positionalTab: { alignment: 'right', relativeTo: 'margin', leader: 'dot' },
			literalSoftHyphens: true,
			fieldInstanceId: 'p1:field-0',
			fieldFlags: { locked: true },
			formField: { kind: 'dropDown', name: 'D', dropDown: { entries: ['a', 'b'], result: 1 } },
			commentIds: ['1', '2'],
			link: { href: 'https://example.test/', tooltip: 't' },
			revision,
			formatRevision: revision,
		};
		expect(runPropertiesFromData(JSON.stringify(props))).toEqual(props);
	});

	it('draws a peer border with numbers only', () => {
		expect(
			characterBorderStyle({ style: 'single', spacePoints: HOSTILE as unknown as number }),
		).toBe('border:0.5pt solid currentColor');
	});
});
