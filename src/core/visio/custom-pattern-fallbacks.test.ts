import { expect, it } from 'vitest';
import { draw, line } from './pattern-test-fixtures';
import { cell, section } from './test-fixtures';

function withFallback(formula: string, attributes = 'V="0" E="#DIV/0!"') {
	const user = section('User', `<Row N="Bad"><Cell N="Value" ${attributes}/></Row>`);
	const escaped = formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;');
	return draw(line(1, cell('LinePattern', 254, escaped) + user), [{ name: 'dots', flags: 1 }]);
}

it.each([
	'USE(IFERROR(NA(),"do")&IFERROR("ts",User.gone))',
	'IFERROR(IF(1/0,USE("a"),USE("b")),USE("dots"))',
	'USE(IFERROR(IFERROR(CHAR(0),CHAR(0)),"dots"))',
	'USE(IFERROR("bad"&CHAR(0),"dots"))',
	'IFERROR(IFERROR(1/0,NA()),USE("dots"))',
	'IFERROR(IF(1,User.Bad,USE("b")),USE("dots"))',
	'IF(ISERROR(User.Bad),USE("dots"),USE("b"))',
	'IF(ISERROR(User.Bad+1),USE("b"),USE("dots"))',
	'IFERROR(THEMEVAL("LinePattern",USE(CHAR(0))),USE("dots"))',
	'IFERROR(THEMEVAL("LinePattern",IF(1/0,1,1)),USE("dots"))',
	'IFERROR(IF(ISERROR(CHAR(0)),USE("dots"),USE("b")),USE("b"))',
	'IFERROR(IF(ISERROR(IF(1/0,1,1)),USE("dots"),USE("b")),USE("b"))',
	'IF(ISERR(User.Bad),USE("dots"),USE("b"))',
	'IF(ISERRVALUE(User.Bad),USE("b"),USE("dots"))',
	'IF(ISERRVALUE(Width),USE("b"),USE("dots"))',
	'IFERROR(IF("TRUE",USE("dots"),USE("b")),USE("b"))',
	'USE(IFERROR(CHAR("100")&"ots","b"))',
])('chooses the pattern in %s', async (formula) => {
	const { pattern, notices } = await withFallback(formula);
	expect(notices).toEqual([]);
	expect(pattern?.line).toHaveLength(1);
});

it.each([
	['IFERROR(User.Bad,USE("dots"))', 'V="0" E="#OTHER!"'],
	['IFERROR(1/User.Bad,USE("dots"))', 'V="0" E="#OTHER!"'],
	['IFERROR(User.Bad+1,USE("dots"))', 'V="broken"'],
	['IFERROR(USE(User.Bad),USE("dots"))', `U="STR" V="${'x'.repeat(4097)}"`],
	['IFERROR(USE(User.gone),USE("dots"))', ''],
	['USE(IFERROR(UNKNOWN(),"dots"))', ''],
	['IFERROR(UNKNOWN(IF(1/0,1,1)),USE("dots"))', ''],
])('keeps the plain line for an unknown or oversized input in %s', async (formula, attributes) => {
	const { pattern, notices } = await withFallback(formula, attributes);
	expect(pattern).toBeUndefined();
	expect(notices).toMatchObject([{ code: 'unsupported-custom-line-pattern' }]);
});

it('reads the selected name only once under nested guards', async () => {
	// A second read of this cell would exceed the 4,096 character budget.
	let formula = 'USE(LEFT(User.Bad,4))';
	for (let i = 0; i < 48; i++) formula = `IFERROR(${formula},User.gone)`;
	const { pattern, notices } = await withFallback(formula, `U="STR" V="dots${'x'.repeat(4092)}"`);
	expect(notices).toEqual([]);
	expect(pattern?.line).toHaveLength(1);
});
