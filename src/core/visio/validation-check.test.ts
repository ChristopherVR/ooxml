import { describe, expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { cell, section, shape } from './test-fixtures';
import { checkVisioValidationRules } from './validation-rules';
import { createRuleEvaluator } from './validation-check';
import {
	drawingWithValidation,
	filterRules,
	nativeValidation as native,
} from './validation-test-fixtures';
import { RuleUnproven } from './validation-values';
import type { VisioValidationRule } from './validation';

const NONE = '4294967295';

/**
 * Visio 16 checked these drawings itself and saved what it found. Every rule must give exactly
 * those issues or say that it was not checked.
 */
describe('the rules of drawings Visio checked', () => {
	it.each([
		['rules-native', 300],
		['cff-native', 50],
	])("%s: every checked rule has Visio's issues", async (name, least) => {
		const bytes = native(name);
		const validation = (await parseVsdx(bytes)).validation!;
		const saved = new Map<string, string[]>();
		for (const { rule, target } of validation.issues!) {
			const key = `${rule!.ruleSetId}/${rule!.ruleId}`;
			saved.set(key, [...(saved.get(key) ?? []), `${target!.pageId}/${target!.shapeId}`]);
		}
		const results = await checkVisioValidationRules(bytes);
		expect(results).toHaveLength(validation.ruleSets!.flatMap((set) => set.rules).length);
		const checked = results.filter((result) => result.status === 'checked');
		expect(checked.length).toBeGreaterThanOrEqual(least);
		for (const { ruleSetId, ruleId, issues } of checked)
			expect({
				ruleId,
				issues: issues.map(({ pageId = NONE, shapeId = NONE }) => `${pageId}/${shapeId}`).sort(),
			}).toEqual({ ruleId, issues: (saved.get(`${ruleSetId}/${ruleId}`) ?? []).sort() });
		for (const result of results)
			if (result.status !== 'checked') {
				expect(result.reason).toBeDefined();
				expect(result.issues).toEqual([]);
			}
	});

	/** Target by target, so that one shape a rule cannot be proven for does not hide the others. */
	it.each([
		['rules-native', 13_900],
		['cff-native', 930],
	])('%s: every proven target agrees with Visio', async (name, least) => {
		const bytes = native(name);
		const validation = (await parseVsdx(bytes)).validation!;
		const set = validation.ruleSets![0]!;
		const rules = set.rules.filter((rule) => rule.filter && rule.target !== 2);
		const evaluator = await createRuleEvaluator(
			bytes,
			rules.map((rule) => rule.filter!),
			{},
			50_000_000,
		);
		const raised = new Set(
			validation.issues!.map(
				({ rule, target }) =>
					`${rule!.ruleSetId}/${rule!.ruleId} ${target?.pageId}/${target?.shapeId}`,
			),
		);
		const wrong: string[] = [];
		let proven = 0;
		for (const rule of rules)
			for (const page of evaluator.scope.pages)
				for (const shape of rule.target === 1 ? [undefined] : page.targets)
					try {
						const result = evaluator.condition(
							rule.filter!,
							shape ? { kind: 'shape', shape, page } : { kind: 'page', page },
						);
						proven++;
						if (result !== raised.has(`${set.id}/${rule.id} ${page.id}/${shape?.id ?? NONE}`))
							wrong.push(
								`${rule.filter} of ${shape?.attributes.get('Name') ?? shape?.id}: ${result}`,
							);
					} catch (error) {
						if (!(error instanceof RuleUnproven)) throw error;
					}
		expect(wrong).toEqual([]);
		expect(proven).toBeGreaterThan(least);
	});
});

const run = async (
	filters: readonly string[],
	contents: string,
	extra: Partial<VisioValidationRule> = {},
	options: { maxSteps?: number } = {},
) =>
	checkVisioValidationRules(
		await drawingWithValidation(filterRules(filters, extra), {
			pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>` }],
		}),
		options,
	);
const box = (id: string, extra = '') =>
	shape(id, cell('PinX', 1) + cell('PinY', 1) + cell('Width', 1) + cell('Height', 1) + extra);

describe('what is not checked', () => {
	it('reports rules without an expression as checked by code', async () => {
		expect(await run([''], box('1'), { test: ' ' })).toEqual([
			{ ruleSetId: '1', ruleId: '1', status: 'not-checked', reason: 'code', issues: [] },
		]);
	});

	it.each([
		// Visio refuses the whole formula for these, wherever they stand.
		'OR(TRUE,NONSENSE())',
		'OR(TRUE,NOT())',
		'OR(TRUE,IS1D)',
		'Width>',
		// Text that may be a date, a unit or a truth value.
		'"5 Jan"=0',
		'"5x"=0',
		'"Yes"=0',
		'"Done"+1=1',
		// A cell that is not in the file, a colour, a value that changes by itself.
		'LocPinY=0',
		'LineColor=0',
		'User.When>0',
		'Pages[Page-1]!PageWidth=8.5',
		'AGGCOUNT(FILTERSET(SHAPESONPAGE(),"RO"&"LE()=0"))>0',
	])('does not claim a result for %s', async (filter) => {
		const when = section('User', `<Row N="When"><Cell N="Value" V="5" F="NOW()"/></Row>`);
		const [result] = await run([filter], box('1', cell('LineColor', '#112233') + when));
		expect(result).toMatchObject({ status: 'not-checked', reason: 'unsupported', issues: [] });
	});

	it('compares words as zero and a palette colour by its index', async () => {
		const results = await run(
			['"Done"="Open"', '"Done"<>"Open"', '"Done"=1', 'LineColor=3', 'LineColor=0'],
			box('1', cell('LineColor', 3)),
		);
		expect(results.map(({ status, issues }) => [status, issues.length])).toEqual([
			['checked', 1],
			['checked', 0],
			['checked', 0],
			['checked', 1],
			['checked', 0],
		]);
	});

	it('computes the ordinary functions a cell may use', async () => {
		const filters = [
			'SIN(PI()/2)=1',
			'ATAN2(0,2)=0',
			'BITAND(6,3)=2',
			'CEILING(1.2)=2',
			'POW(2,10)=1024',
			'STRSAME(LEFT("Done"),"D")',
			'STRSAME(INDEX(1,"a|b","|"),"b")',
			'FIND("N","Done",1,TRUE)=3',
			'STRSAME(SUBSTITUTE("aa","a","b",2),"ab")',
		];
		const results = await run(filters, box('1'));
		expect(results.map(({ status, issues }) => [status, issues.length])).toEqual(
			filters.map(() => ['checked', 1]),
		);
	});

	it('follows the examples and edges of the ShapeSheet reference and [MS-VSDX]', async () => {
		const filters = [
			// Signs, halves and rounding of negative numbers.
			'SIGN(-5)=-1',
			'SIGN(0.00000000001)=0',
			'SIGN(0.00000000001,0)=1',
			'SIGN(-0.3,-0.5)=0',
			'INTUP(3.2)=4',
			'INTUP(-3.2)=-3',
			'TRUNC(123.654,-1)=120',
			'TRUNC(-2.5,0)=-2',
			'CEILING(-3.7)=-4',
			'CEILING(3.7,0.25)=3.75',
			'CEILING(2.5)=3',
			'CEILING(5,0)=0',
			'FLOOR(-3.7)=-3',
			'FLOOR(3.7,0.5)=3.5',
			'FLOOR(0,-1)=0',
			'POW(5,2)=25',
			'POW(-2,3)=-8',
			'POW(4,0)=1',
			// Angles: y comes before x, plain numbers are radians, and RAD reads them as degrees.
			'ABS(ATAN2(1,SQRT(3))-30 deg)<0.0001',
			'ATAN2(0,0)=0',
			'ABS(SIN(45 deg)-0.7071)<0.0001',
			'ABS(COSH(45 deg)-1.3246)<0.0001',
			'ABS(TANH(1)-0.7616)<0.0001',
			'ABS(RAD(45)-45 deg)<0.0001',
			'RAD(45 deg)=45 deg',
			'DEG(PI())=180 deg',
			'ABS(ANG360(395 deg)-35 deg)<0.0001',
			'ABS(ANG360(-9.8 rad)-2.7664 rad)<0.0001',
			'ABS(LN(42)-3.7377)<0.0001',
			'ABS(LOG10(42)-1.6232)<0.0001',
			// Bits are 16 wide.
			'BITNOT(6)=65529',
			'BITOR(12,6)=14',
			'BITXOR(12,6)=10',
			// A negative count is the whole text; a missing item is the text for it.
			'STRSAME(LEFT("Done",-1),"Done")',
			'STRSAME(RIGHT("Done",9),"Done")',
			'STRSAME(LEFT("Done",0),"")',
			'STRSAME(INDEX(3,"cat;rat;;goat"),"goat")',
			'STRSAME(INDEX(54,";1;2;3;",,"none"),"none")',
			'STRSAME(INDEX(-1,"a;b"),"")',
			'FIND("2003","January 1, 2003")=12',
			'FIND("N","Done",,TRUE)=3',
			'STRSAME(SUBSTITUTE("aAa","A","b",,TRUE),"bbb")',
			'STRSAME(SUBSTITUTE("aa","a","b",3),"aa")',
		];
		const results = await run(filters, box('1'));
		expect(
			results.flatMap(({ status, issues }, index) =>
				status === 'checked' && issues.length === 1 ? [] : [filters[index]],
			),
		).toEqual([]);
	});

	it('takes the errors Microsoft documents as errors, and claims nothing it leaves open', async () => {
		const errors = [
			'LN(0)',
			'LOG10(-1)',
			'ASIN(1.5)',
			'ACOS(-2)',
			'CEILING(2,-1)',
			'FLOOR(-2,1)',
			'FIND("x","Done")',
			'FIND("D","Done",0)',
			'FIND("D","Done",5)',
			'SUBSTITUTE("aa","a","b",0)',
		];
		const caught = await run(
			errors.map((source) => `ISERROR(${source})`),
			box('1'),
		);
		expect(caught.map(({ status, issues }) => [status, issues.length])).toEqual(
			errors.map(() => ['checked', 1]),
		);
		// A rule that ends in one does not hold.
		expect(await run(['LN(0)=0'], box('1'))).toMatchObject([{ status: 'checked', issues: [] }]);
		for (const filter of [
			'SIN()=0',
			// Not a function of Visio.
			'EXP(0)=1',
			// The two references disagree.
			'POW(0,0)=1',
			'0^0=1',
			'POW(0,-1)=0',
			'POW(-8,0.5)=0',
			'POW(-2,-2)=0.25',
			// An error for a missing item that is not missing.
			'STRSAME(INDEX(0,"a;b",";",1/0),"a")',
			'LN(1 in)=0',
		])
			expect((await run([filter], box('1')))[0], filter).toMatchObject({
				status: 'not-checked',
				reason: 'unsupported',
			});
	});

	it('takes ONLAYER of a page as the error Visio gave', async () => {
		const filters = ['ISERROR(ONLAYER("Notes"))', 'ONLAYER("Notes")', 'NOT(ONLAYER("Notes"))'];
		const results = await run(filters, box('1'), { target: 1 });
		expect(results.map(({ status, issues }) => [status, issues.length])).toEqual([
			['checked', 1],
			['checked', 0],
			['checked', 0],
		]);
	});

	it('finds no boundary on a page without containers, and claims none beside one', async () => {
		const filter = 'AGGCOUNT(ONBOUNDARYOF())=0';
		expect(await run([filter], box('1'))).toMatchObject([
			{ status: 'checked', issues: [{ shapeId: '1' }] },
		]);
		const container = section(
			'User',
			`<Row N="msvStructureType"><Cell N="Value" V="Container" U="STR"/></Row>`,
		);
		expect(await run([filter], box('1') + box('2', container))).toMatchObject([
			{ status: 'not-checked', reason: 'unsupported', issues: [] },
		]);
	});

	it('does not check one of two rules with the same ID, and runs no disabled set', async () => {
		const validation = filterRules(['TRUE', 'TRUE', 'TRUE']);
		validation.ruleSets![0]!.rules[1]!.id = '1';
		validation.ruleSets!.push({ ...filterRules(['TRUE']).ruleSets![0]!, id: '2', enabled: false });
		const bytes = await drawingWithValidation(validation, {
			pages: [{ id: '0', contents: `<Shapes>${box('1')}</Shapes>` }],
		});
		expect((await checkVisioValidationRules(bytes)).map((rule) => rule.status)).toEqual([
			'not-checked',
			'not-checked',
			'checked',
		]);
	});

	it('leaves an ignored rule out', async () => {
		expect(await run(['TRUE'], box('1'), { ignored: true })).toMatchObject([
			{ status: 'ignored', issues: [] },
		]);
	});

	it('trusts no relationship that only one side names', async () => {
		const container =
			cell('Relationships', 0, 'SUM(DEPENDSON(1,Sheet.2!SheetRef()))') +
			section('User', `<Row N="msvStructureType"><Cell N="Value" V="Container" U="STR"/></Row>`);
		const back = cell('Relationships', 0, 'SUM(DEPENDSON(4,Sheet.1!SheetRef()))');
		const filter = ['AGGCOUNT(CONTAINERMEMBERS())=1'];
		expect((await run(filter, box('1', container) + box('2')))[0]).toMatchObject({
			status: 'not-checked',
		});
		expect((await run(filter, box('1', container) + box('2', back)))[0]).toMatchObject({
			status: 'checked',
			issues: [{ pageId: '0', shapeId: '1' }],
		});
	});

	it('does not read a drawing without rules twice', async () => {
		expect(await checkVisioValidationRules(await drawingWithValidation({}))).toEqual([]);
	});
});

describe('the shared work limit', () => {
	const many = (count: number) =>
		Array.from({ length: count }, (_, index) => box(String(index + 1))).join('');
	// Every shape filters every shape, with a filter per rule that cannot be shared.
	const costly = (index: number) =>
		`AGGCOUNT(FILTERSET(SHAPESONPAGE(),"AND(Width>${index},AGGCOUNT(FILTERSET(SHAPESONPAGE(),""Height>${index}""))>0)"))>0`;

	it('covers all rules and shapes together', async () => {
		const results = await run(['Width=1', costly(1), 'Width=1'], many(200), {}, { maxSteps: 2500 });
		expect(results[0]).toMatchObject({ status: 'checked' });
		expect(results[0]!.issues).toHaveLength(200);
		// The limit is spent: what comes later is not checked either, and nothing is called passed.
		expect(results[1]).toMatchObject({ status: 'not-checked', reason: 'limit', issues: [] });
		expect(results[2]).toMatchObject({ status: 'not-checked', reason: 'limit', issues: [] });
	});

	it('counts reading the expressions', async () => {
		const long = `LEN("${'a'.repeat(8000)}")>0`;
		const [read] = await run([long], box('1'), {}, { maxSteps: 900 });
		expect(read).toMatchObject({ status: 'not-checked', reason: 'limit' });
	});

	it('follows the order of evaluation of Visio', async () => {
		const filters = ['TRUE=Width>1', '1=2<3', '3>2>1', '-Width<0', '-2^2=4', '2^3^2=64'];
		const results = await run(filters, box('1'));
		expect(results.map((rule) => rule.issues.length)).toEqual([0, 1, 0, 1, 1, 1]);
	});

	it('ends a hostile set of rules', async () => {
		const bomb = `LEN(${'SUBSTITUTE('.repeat(20)}REPLACE("${'a'.repeat(2000)}",1,0,"a")${`,"a","${'a'.repeat(300)}")`.repeat(20)})>0`;
		const filters = [
			bomb,
			`${'NOT('.repeat(80)}TRUE${')'.repeat(80)}`,
			...Array.from({ length: 300 }, (_, index) => costly(index)),
		];
		const started = performance.now();
		const results = await run(filters, many(1500));
		expect(performance.now() - started).toBeLessThan(20_000);
		expect(results).toHaveLength(filters.length);
		expect(results[0]).toMatchObject({ status: 'not-checked' });
		expect(results[1]).toMatchObject({ status: 'not-checked' });
		expect(results.at(-1)).toMatchObject({ status: 'not-checked', reason: 'limit' });
	});

	it('says so when the rules read more cells than it keeps', async () => {
		const cells = Array.from({ length: 150 }, (_, index) => `Wanted${index}`);
		const instances = Array.from({ length: 2000 }, (_, index) =>
			shape(String(index + 1), '', 'Master="1"'),
		).join('');
		const bytes = await drawingWithValidation(
			filterRules(['ROLE()=1', cells.map((name) => `${name}=1`).join('+')]),
			{
				pages: [{ id: '0', contents: `<Shapes>${instances}</Shapes>` }],
				masters: [{ id: '1', shapes: box('1', cells.map((name) => cell(name, 1)).join('')) }],
			},
		);
		const results = await checkVisioValidationRules(bytes);
		expect(results).toMatchObject([
			{ status: 'checked', issues: [] },
			{ status: 'not-checked', reason: 'limit' },
		]);
	}, 60_000);
});
