import { expect, it } from 'vitest';
import { computedFields } from './computed-fields';
import { docInfoFieldResult } from './doc-property-field';
import { dateFieldResult } from './field-date';
import { wordDayPeriods } from './field-date-locale';
import type { DocumentModel, Paragraph, TextRun } from './model';
import { parseRunStyleCatalog } from './character-styles';
import { fieldResultLanguage } from './run-language';

// Expected values are Word 16's own results for the same fields and languages (December 2026).

const morning = new Date(2026, 11, 17, 8, 45);
const evening = new Date(2026, 1, 3, 16, 0);

it.each([
	['ja-JP', '8:45 \u5348\u524d', '4:00 \u5348\u5f8c'],
	['zh-CN', '8:45 \u4e0a\u5348', '4:00 \u4e0b\u5348'],
	['zh-TW', '8:45 \u4e0a\u5348', '4:00 \u4e0b\u5348'],
	['ko-KR', '8:45 \uc624\uc804', '4:00 \uc624\ud6c4'],
	['ar-SA', '8:45 \u0635', '4:00 \u0645'],
	['he-IL', '8:45 \u05dc\u05e4\u05e0\u05d4"\u05e6', '4:00 \u05d0\u05d7\u05d4"\u05e6'],
	['es-MX', '8:45 A. M.', '4:00 P. M.'],
	['cs-CZ', '8:45 DOP.', '4:00 ODP.'],
	['el-GR', '8:45 \u03a0\u039c', '4:00 \u039c\u039c'],
	['tr-TR', '8:45 \u00d6\u00d6', '4:00 \u00d6S'],
	['vi-VN', '8:45 SA', '4:00 CH'],
	['de-AT', '8:45 AM', '4:00 PM'],
	['pl-PL', '8:45 AM', '4:00 PM'],
])('localizes the AM/PM designator in %s', (locale, am, pm) => {
	expect(dateFieldResult('TIME', 'TIME \\@ "h:mm AM/PM"', morning, locale)).toBe(am);
	expect(dateFieldResult('TIME', 'TIME \\@ "h:mm AM/PM"', evening, locale)).toBe(pm);
});

it('shows am/pm as the language writes it and AM/PM in capitals', () => {
	expect(dateFieldResult('TIME', 'TIME \\@ "h:mm am/pm"', morning, 'es-MX')).toBe('8:45 a. m.');
	expect(dateFieldResult('TIME', 'TIME \\@ "h:mm am/pm"', evening, 'cs-CZ')).toBe('4:00 odp.');
	expect(dateFieldResult('TIME', 'TIME \\@ "h:mm am/pm"', morning, 'en-US')).toBe('8:45 AM');
	// The other date fields' pictures read the same way.
	const properties = { core: { created: evening.toISOString() }, app: {}, custom: [] };
	expect(docInfoFieldResult('CREATEDATE \\@ "h:mm AM/PM"', properties, 'ja-JP')).toBe(
		'4:00 \u5348\u5f8c',
	);
});

it('keeps tt literal, as Word field pictures have no such token', () => {
	expect(dateFieldResult('TIME', 'TIME \\@ "h:mm tt"', morning)).toBe('8:45 tt');
});

it('uses the default DATE and TIME pictures of the result language', () => {
	expect(dateFieldResult('DATE', 'DATE', evening, 'de-DE')).toBe('03.02.2026');
	expect(dateFieldResult('DATE', 'DATE', evening, 'nl-NL')).toBe('3-2-2026');
	expect(dateFieldResult('DATE', 'DATE', evening, 'en-GB')).toBe('03/02/2026');
	expect(dateFieldResult('DATE', 'DATE', evening, 'ja-JP')).toBe('2026/02/03');
	expect(dateFieldResult('DATE', 'DATE', evening, 'en-US')).toBe('2/3/2026');
	expect(dateFieldResult('TIME', 'TIME', morning, 'de-DE')).toBe('8:45 ');
	expect(dateFieldResult('TIME', 'TIME', morning, 'es-MX')).toBe('8:45 a. m.');
	expect(dateFieldResult('TIME', 'TIME', morning, 'sv-SE')).toBe('8.45 ');
	expect(dateFieldResult('TIME', 'TIME', morning, 'ja-JP')).toBe('\u5348\u524d8\u664245\u5206');
	expect(dateFieldResult('TIME', 'TIME', morning, 'ko-KR')).toBe('\uc624\uc804 8\uc2dc 45\ubd84');
	expect(dateFieldResult('DATE', 'DATE', evening, 'de-LU')).toBe('03.02.2026');
	expect(wordDayPeriods('de-LU')).toEqual(['AM', 'PM']);
	expect(wordDayPeriods('not a tag')).toEqual(['AM', 'PM']);
});

// Word 16.0.20625, TIME updated with the result language in w:lang/@w:val.
// Afternoon results distinguish the 24-hour clock from a missing designator.
it.each([
	['zh-CN', '8时45分', '14时49分'],
	['zh-SG', '8时45分', '14时49分'],
	['zh-TW', '8:45 AM', '2:49 PM'],
])(
	'uses the default Chinese TIME in %s only without an explicit or host picture',
	(locale, am, pm) => {
		const afternoon = new Date(2026, 11, 20, 14, 49);
		expect(dateFieldResult('TIME', 'TIME', morning, locale)).toBe(am);
		expect(dateFieldResult('TIME', 'TIME', afternoon, locale)).toBe(pm);
		expect(dateFieldResult('TIME', 'TIME \\@ "h:mm AM/PM"', afternoon, locale)).toBe('2:49 下午');
		expect(dateFieldResult('TIME', 'TIME', afternoon, locale, { time: 'h:mm am/pm' })).toBe(
			'2:49 下午',
		);
	},
);

it.each([
	['zh-CN', '15时0分'],
	['zh-SG', '15时0分'],
	['zh-TW', '3:00 PM'],
	['ja-JP', '午後3時0分'],
	['ko-KR', '오후 3시 0분'],
])('matches the minute padding Word showed at the hour in %s', (locale, expected) => {
	expect(dateFieldResult('TIME', 'TIME', new Date(2026, 11, 20, 15, 0), locale)).toBe(expected);
});

it.each(['zh-HK', 'zh-MO'])('shows the long date Word gives TIME in %s', (locale) => {
	const afternoon = new Date(2026, 11, 20, 14, 49);
	expect(dateFieldResult('TIME', 'TIME', afternoon, locale)).toBe('2026年12月20日星期日');
	expect(dateFieldResult('TIME', 'TIME \\@ "H:mm"', afternoon, locale)).toBe('14:49');
});

it('takes the host machine formats for fields in its language', () => {
	const defaults = { date: 'yyyy-MM-dd', time: 'HH:mm', language: 'en-US' };
	expect(dateFieldResult('DATE', 'DATE', evening, 'en-US', defaults)).toBe('2026-02-03');
	expect(dateFieldResult('TIME', 'TIME', evening, 'en-US', defaults)).toBe('16:00');
	// Another language keeps its own default, and an explicit picture wins.
	expect(dateFieldResult('DATE', 'DATE', evening, 'de-DE', defaults)).toBe('03.02.2026');
	expect(dateFieldResult('DATE', 'DATE \\@ "d MMMM"', evening, 'en-US', defaults)).toBe(
		'3 February',
	);
	// Without a language the formats apply to every field; a bare language covers its regions.
	expect(dateFieldResult('DATE', 'DATE', evening, 'de-DE', { date: 'd/M' })).toBe('3/2');
	expect(dateFieldResult('TIME', 'TIME', evening, 'en-GB', { time: 'H.mm', language: 'en' })).toBe(
		'16.00',
	);
});

const run = (props: Partial<TextRun>): TextRun => ({ text: '', ...props });

it('reads a complex-script run in its bidi language and ignores the East Asian one', () => {
	expect(fieldResultLanguage(run({ language: 'en-US', bidiLanguage: 'he-IL', rtl: true }))).toBe(
		'he-IL',
	);
	expect(
		fieldResultLanguage(
			run({ language: 'en-US', bidiLanguage: 'ar-EG', forceComplexScript: true }),
		),
	).toBe('ar-EG');
	// Measured: an rtl run without a bidi language shows Arabic (Saudi Arabia).
	expect(fieldResultLanguage(run({ language: 'fr-FR', rtl: true }))).toBe('ar-SA');
	// Not marked as complex script: the bidi language is not used.
	expect(fieldResultLanguage(run({ language: 'en-US', bidiLanguage: 'ar-SA' }))).toBe('en-US');
	// Word 16 shows English for an English run with a Japanese East Asian language.
	expect(
		fieldResultLanguage(
			run({ language: 'en-US', eastAsiaLanguage: 'ja-JP', fontHint: 'eastAsia' }),
		),
	).toBe('en-US');
});

it('resolves the bidi language through styles and document defaults', () => {
	const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
	const catalog = parseRunStyleCatalog(
		`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault></w:docDefaults>` +
			`<w:style w:type="character" w:styleId="Hebrew"><w:rPr><w:lang w:bidi="he-IL"/></w:rPr></w:style></w:styles>`,
	);
	expect(fieldResultLanguage(run({ rtl: true }), { runCatalog: catalog })).toBe('ar-SA');
	expect(fieldResultLanguage(run({ rtl: true, style: 'Hebrew' }), { runCatalog: catalog })).toBe(
		'he-IL',
	);
});

it('shows a DATE field in an rtl run in its bidi language', () => {
	const paragraph: Paragraph = {
		type: 'paragraph',
		id: 'p1',
		runs: [
			run({ fieldChar: 'begin', rtl: true, bidiLanguage: 'ar-SA' }),
			run({ fieldCode: ' TIME \\@ "h:mm AM/PM" ' }),
			run({ fieldChar: 'separate' }),
			run({ text: 'stale', language: 'en-US', rtl: true, bidiLanguage: 'ar-SA' }),
			run({ fieldChar: 'end' }),
		],
	};
	const model = { blocks: [paragraph], warnings: [] } as unknown as DocumentModel;
	const fields = computedFields(model, { now: evening });
	expect(fields.result({ from: 0, instr: paragraph.runs[1]!.fieldCode! }, paragraph)?.text).toBe(
		'4:00 \u0645',
	);
});
