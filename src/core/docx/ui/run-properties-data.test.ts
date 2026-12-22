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

	it('keeps no hostile value of a text effect, however deep', () => {
		const color = { srgb: `red;${HOSTILE}`, alpha: HOSTILE };
		const read = (props: unknown) => runPropertiesFromData(JSON.stringify(props));
		expect(read({ textGlow: { rad: 5, color } })).toEqual({ textGlow: { rad: 5 } });
		expect(read({ textGlow: { rad: 5, color: { scheme: HOSTILE } } })).toEqual({
			textGlow: { rad: 5 },
		});
		expect(
			read({ textGlow: { rad: 5, color: { srgb: '112233', satMod: HOSTILE, x: 1 } } }),
		).toEqual({ textGlow: { rad: 5, color: { srgb: '112233' } } });
		expect(
			read({
				textOutline: { widthEmu: 1, none: HOSTILE, custom: HOSTILE, color },
				textShadow: { blurRad: 1, dist: 2, dir: 3, none: HOSTILE, color },
				stylisticSets: [
					{ id: HOSTILE, on: true },
					{ id: 2, on: true },
				],
				contextualAlternates: HOSTILE,
			}),
		).toEqual({
			textOutline: { widthEmu: 1 },
			textShadow: { blurRad: 1, dist: 2, dir: 3 },
			stylisticSets: [{ id: 2, on: true }],
		});
		expect(pasted({ textGlow: { rad: 9525, color }, textFill: { color } })).toBe(
			'text-shadow:0 0 1px #4472c4',
		);
	});

	it('copies colour modifiers in their order, which they apply in', () => {
		const data = '{"textFill":{"color":{"lumOff":1,"scheme":"tx1","lumMod":2}}}';
		expect(JSON.stringify(runPropertiesFromData(data))).toBe(data);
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
			textShadow: { blurRad: 1, dist: 2, dir: 3, none: true, color: { srgb: '000000' } },
			textReflection: { blurRad: 1, dist: 2, endPos: 3, sy: -100000 },
			textGlow: { rad: 5, color: { scheme: 'accent1', satMod: 175000, alpha: 60000 } },
			textOutline: { widthEmu: 9525, color: { srgb: 'ff0000' } },
			textFill: { none: true },
			stylisticSets: [{ id: 20, on: false }],
			contextualAlternates: false,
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

	it('keeps a tracked change whose author has a long name', () => {
		const formatRevision = {
			kind: 'formatChange',
			author: 'a'.repeat(300),
			id: '1',
			previousRunPropertiesXml: '<w:rPr xmlns:w="urn:x"/>',
		};
		expect(runPropertiesFromData(JSON.stringify({ formatRevision }))).toEqual({ formatRevision });
	});

	it('draws a peer border with numbers only', () => {
		expect(
			characterBorderStyle({ style: 'single', spacePoints: HOSTILE as unknown as number }),
		).toBe('border:0.5pt solid currentColor');
	});
});
