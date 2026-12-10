import { describe, expect, it } from 'vitest';
import { parseXml } from './xml';
import {
	addsParagraphSpacing,
	attachesFootnotesToBodyColumns,
	autofitOverhangsCellMargins,
	compatibilityProfile,
	fitsSpaceAfterAboveNotes,
	keepsSpaceBeforePageBreak,
	keepsWrappingFloatsAboveBottomMargin,
	readCompatibilitySettings,
	readPunctuationCompression,
	squeezesSpacesToHalfAverageWidth,
	usesModernFootnoteLayout,
} from './compatibility';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function compat(inner: string) {
	return parseXml(`<w:compat xmlns:w="${W}">${inner}</w:compat>`).documentElement;
}
const mode = (value: string, uri = 'http://schemas.microsoft.com/office/word') =>
	`<w:compatSetting w:name="compatibilityMode" w:uri="${uri}" w:val="${value}"/>`;

describe('readCompatibilitySettings', () => {
	it.each([
		['0', false],
		['on', true],
		['unknown', undefined],
	] as const)(
		'reads table style precedence from a Word compatSetting set to %s',
		(value, expected) => {
			const tableSetting = mode(value).replace(
				'compatibilityMode',
				'overrideTableStyleFontSizeAndJustification',
			);
			expect(
				readCompatibilitySettings(compat(tableSetting)).overrideTableStyleFontSizeAndJustification,
			).toBe(expected);
		},
	);

	it('reads the Word compatibility mode and the HTML auto spacing option', () => {
		expect(
			readCompatibilitySettings(compat(`<w:doNotUseHTMLParagraphAutoSpacing/>${mode('14')}`)),
		).toEqual({ compatibilityMode: 14, doNotUseHtmlParagraphAutoSpacing: true });
	});

	it('keeps only an enabled floating-table break restriction', () => {
		expect(readCompatibilitySettings(compat('<w:doNotBreakWrappedTables/>'))).toEqual({
			doNotBreakWrappedTables: true,
		});
		expect(readCompatibilitySettings(compat('<w:doNotBreakWrappedTables w:val="0"/>'))).toEqual({});
	});

	it.each([
		['<w:doNotExpandShiftReturn/>', true],
		['<w:doNotExpandShiftReturn w:val="on"/>', true],
		['<w:doNotExpandShiftReturn w:val="0"/>', undefined],
		['', undefined],
	])('reads the soft line break option from %s', (element, expected) => {
		expect(readCompatibilitySettings(compat(element))).toEqual(
			expected ? { doNotExpandShiftReturn: true } : {},
		);
	});

	it('ignores other URIs, invalid values and switched-off options', () => {
		expect(readCompatibilitySettings(compat(mode('15', 'urn:other')))).toEqual({});
		expect(readCompatibilitySettings(compat(mode('abc')))).toEqual({});
		expect(readCompatibilitySettings(compat(mode('0')))).toEqual({});
		expect(
			readCompatibilitySettings(compat('<w:doNotUseHTMLParagraphAutoSpacing w:val="0"/>')),
		).toEqual({});
		expect(readCompatibilitySettings(undefined)).toEqual({});
	});
});

describe('compatibilityProfile', () => {
	it.each([undefined, 11, 12, 14, 15])(
		'uses the measured wrapping float limit in mode %s',
		(mode) => {
			const profile = compatibilityProfile(mode === undefined ? {} : { compatibilityMode: mode });
			expect(keepsWrappingFloatsAboveBottomMargin(profile)).toBe(mode === 15);
		},
	);

	it('is modern from mode 15 and legacy for 11 to 14 or no mode', () => {
		expect(compatibilityProfile({ compatibilityMode: 15 }).generation).toBe('modern');
		expect(compatibilityProfile({ compatibilityMode: 16 }).generation).toBe('modern');
		for (const value of [11, 12, 13, 14])
			expect(compatibilityProfile({ compatibilityMode: value }).generation).toBe('legacy');
		expect(compatibilityProfile({})).toEqual({
			generation: 'legacy',
			doNotUseHtmlParagraphAutoSpacing: false,
			doNotExpandShiftReturn: false,
			forgetLastTabAlignment: false,
		});
	});

	it.each([
		[undefined, true, false, false],
		[11, true, false, false],
		[12, true, false, true],
		[13, true, false, false],
		[14, true, false, true],
		[15, false, true, false],
		[16, true, false, false],
	])(
		'mode %s: keep page-break space %s, modern notes %s, body-column notes %s',
		(value, keepSpace, modernNotes, bodyColumnNotes) => {
			const profile = compatibilityProfile(value === undefined ? {} : { compatibilityMode: value });
			expect(keepsSpaceBeforePageBreak(profile)).toBe(keepSpace);
			expect(usesModernFootnoteLayout(profile)).toBe(modernNotes);
			expect(attachesFootnotesToBodyColumns(profile)).toBe(bodyColumnNotes);
		},
	);

	it.each([undefined, 11, 12, 14, 15, 16])(
		'fits the last space after above the notes only from mode 15 (mode %s, #1095)',
		(value) => {
			const profile = compatibilityProfile(value === undefined ? {} : { compatibilityMode: value });
			expect(fitsSpaceAfterAboveNotes(profile)).toBe(value !== undefined && value >= 15);
		},
	);

	it('adds paragraph spacing only with doNotUseHTMLParagraphAutoSpacing', () => {
		expect(addsParagraphSpacing(compatibilityProfile({}))).toBe(false);
		expect(
			addsParagraphSpacing(compatibilityProfile({ doNotUseHtmlParagraphAutoSpacing: true })),
		).toBe(true);
	});

	it('lets legacy AutoFit tables overhang the text column by the cell margins', () => {
		expect(autofitOverhangsCellMargins(compatibilityProfile({ compatibilityMode: 15 }))).toBe(
			false,
		);
		for (const value of [12, 14])
			expect(autofitOverhangsCellMargins(compatibilityProfile({ compatibilityMode: value }))).toBe(
				true,
			);
		expect(autofitOverhangsCellMargins(compatibilityProfile({}))).toBe(true);
	});
});

describe('squeezesSpacesToHalfAverageWidth (#751)', () => {
	const settings = (value: string) =>
		parseXml(
			`<w:settings xmlns:w="${W}"><w:characterSpacingControl w:val="${value}"/></w:settings>`,
		).documentElement;
	const legacy = compatibilityProfile({ compatibilityMode: 14 });
	const theme = { fontTheme: { eastAsia: 'minor' as const } };

	it('reads only the settings that compress punctuation', () => {
		expect(readPunctuationCompression(settings('compressPunctuation'))).toBe('compressPunctuation');
		expect(readPunctuationCompression(settings('compressPunctuationAndJapaneseKana'))).toBe(
			'compressPunctuationAndJapaneseKana',
		);
		expect(readPunctuationCompression(settings('doNotCompress'))).toBeUndefined();
		expect(readPunctuationCompression(undefined)).toBeUndefined();
	});

	it('needs a legacy mode, punctuation compression and an East Asian theme default font', () => {
		expect(squeezesSpacesToHalfAverageWidth(legacy, 'compressPunctuation', theme)).toBe(true);
		expect(
			squeezesSpacesToHalfAverageWidth(compatibilityProfile({}), 'compressPunctuation', {
				fontTheme: { eastAsia: 'majorEastAsia' },
			}),
		).toBe(true);
		expect(
			squeezesSpacesToHalfAverageWidth(
				compatibilityProfile({ compatibilityMode: 15 }),
				'compressPunctuation',
				theme,
			),
		).toBe(false);
		expect(squeezesSpacesToHalfAverageWidth(legacy, undefined, theme)).toBe(false);
		expect(
			squeezesSpacesToHalfAverageWidth(legacy, 'compressPunctuation', {
				fontTheme: { eastAsia: 'minorHAnsi' },
			}),
		).toBe(false);
		expect(
			squeezesSpacesToHalfAverageWidth(legacy, 'compressPunctuation', {
				fontFamilyEastAsia: 'Times New Roman',
			}),
		).toBe(false);
	});

	it('also squeezes with a double-byte East Asian font named in the document defaults', () => {
		// Word 16, no mode: MS Mincho, SimSun and 宋体 squeeze; Arial or an unknown name does not.
		for (const name of ['MS Mincho', 'SimSun', '宋体'])
			expect(
				squeezesSpacesToHalfAverageWidth(legacy, 'compressPunctuation', {
					fontFamilyEastAsia: name,
				}),
			).toBe(true);
		for (const name of ['Arial', 'Zzyzx Sans'])
			expect(
				squeezesSpacesToHalfAverageWidth(legacy, 'compressPunctuation', {
					fontFamilyEastAsia: name,
				}),
			).toBe(false);
	});
});
