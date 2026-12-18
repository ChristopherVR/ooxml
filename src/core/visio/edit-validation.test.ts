import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { fixture, shape } from './test-fixtures';
import type { VisioValidationIssue } from './validation';
import { checkVisioValidationRules } from './validation-rules';
import { drawingWithValidation, filterRules, nativeValidation } from './validation-test-fixtures';

const NONE = '4294967295';
const part = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/validation.xml')!.async('string');
const model = async (bytes: Uint8Array) => (await parseVsdx(bytes)).validation!;
const name = (issue: VisioValidationIssue) =>
	`${issue.rule?.ruleSetId}/${issue.rule?.ruleId} ${issue.target?.pageId}/${issue.target?.shapeId}${issue.ignored ? ' ignored' : ''}`;
const names = async (bytes: Uint8Array) => ((await model(bytes)).issues ?? []).map(name).sort();
const apply = async (bytes: Uint8Array, ...edits: VisioEdit[]) => editVsdx(bytes, edits);

/** Runs the drawing's rules and saves what they found, as the viewer does. */
async function check(bytes: Uint8Array) {
	const results = await checkVisioValidationRules(bytes);
	const rules = results.filter((rule) => rule.status === 'checked');
	return apply(bytes, { type: 'record-validation', rules, validated: '2026-12-19T10:00:00' });
}

/**
 * Four files Visio 16 saved in a row: checked, three issues ignored, checked again after another
 * shape lost its text, and a rule ignored.
 */
describe('against the files Visio saved', () => {
	it('finds nothing new in a drawing Visio just checked', async () => {
		const bytes = nativeValidation('ignore-checked');
		expect(await check(bytes)).toMatchObject({ changedParts: [], bytes });
	});

	it('ignores an issue as Visio saves it', async () => {
		const bytes = nativeValidation('ignore-checked');
		const issues = (await model(nativeValidation('ignore-ignored-issues'))).issues!;
		const ignore = issues
			.filter((issue) => issue.ignored)
			.map(({ id }) => ({
				type: 'ignore-validation' as const,
				target: { issueId: id },
				ignored: true,
			}));
		expect(ignore).toHaveLength(3);
		const edited = await apply(bytes, ...ignore);
		expect(edited.changedParts).toEqual(['visio/validation.xml']);
		expect((await model(edited.bytes)).issues).toEqual(issues);
		const back = await apply(edited.bytes, ...ignore.map((edit) => ({ ...edit, ignored: false })));
		expect((await model(back.bytes)).issues).toEqual((await model(bytes)).issues);
		expect(await part(back.bytes)).not.toContain(' Ignored');
	});

	it('checks again after an edit and keeps what Visio keeps', async () => {
		// The drawing of the third file, with the issues of the second.
		const after = nativeValidation('ignore-rechecked');
		const zip = await JSZip.loadAsync(after);
		zip.file('visio/validation.xml', await part(nativeValidation('ignore-ignored-issues')));
		const before = await zip.generateAsync({ type: 'uint8array' });
		const edited = await check(before);
		expect(await names(edited.bytes)).toEqual(await names(after));
		// Every issue that stayed has the ID it had.
		const ids = (issues: VisioValidationIssue[]) => new Map(issues.map((i) => [name(i), i.id]));
		const old = ids((await model(before)).issues!);
		const now = ids((await model(edited.bytes)).issues!);
		expect([...old].filter(([key]) => now.has(key)).every(([key, id]) => now.get(key) === id)).toBe(
			true,
		);
		expect(new Set(now.values()).size).toBe(now.size);
		expect((await model(edited.bytes)).properties!.lastValidated).toBe('2026-12-19T10:00:00');
	});

	it('ignores a rule as Visio saves it, and leaves its issues alone', async () => {
		const bytes = nativeValidation('ignore-rechecked');
		const saved = await model(nativeValidation('ignore-ignored-rule'));
		const edited = await apply(bytes, {
			type: 'ignore-validation',
			target: { ruleSetId: '3', ruleId: '2' },
			ignored: true,
		});
		expect((await model(edited.bytes)).ruleSets).toEqual(saved.ruleSets);
		expect(await names((await check(edited.bytes)).bytes)).toEqual(saved.issues!.map(name).sort());
	});
});

const pages = [{ id: '0', contents: `<Shapes>${shape('1')}${shape('2')}</Shapes>` }];
const issue = (id: string, rule: [string, string], target: [string, string]) => ({
	id,
	target: { pageId: target[0], shapeId: target[1] },
	rule: { ruleSetId: rule[0], ruleId: rule[1] },
});

describe('what a check keeps', () => {
	it('keeps issues of unchecked rules, drops those of switched off sets and gone shapes', async () => {
		const validation = filterRules(['TRUE', 'NONSENSE()']);
		validation.ruleSets!.push({ ...filterRules(['TRUE']).ruleSets![0]!, id: '2', enabled: false });
		validation.issues = [
			issue('5', ['1', '2'], ['0', '1']),
			issue('6', ['1', '2'], ['0', '99']),
			issue('7', ['2', '1'], ['0', '1']),
			issue('8', ['9', '9'], ['0', '1']),
			issue('9', ['1', '2'], [NONE, NONE]),
		];
		const bytes = await drawingWithValidation(validation, { pages });
		const edited = await check(bytes);
		expect((await model(edited.bytes)).issues).toEqual([
			validation.issues[0],
			validation.issues[3],
			validation.issues[4],
			issue('10', ['1', '1'], ['0', '1']),
			issue('11', ['1', '1'], ['0', '2']),
		]);
	});

	it('gives free 32-bit numbers when a saved issue has the last one', async () => {
		const taken = ['1', '4294967294', NONE, '9999999999'];
		const validation = filterRules(['TRUE', 'NONSENSE()']);
		validation.issues = taken.map((id) => issue(id, ['1', '2'], [NONE, NONE]));
		const edited = await check(await drawingWithValidation(validation, { pages }));
		expect((await model(edited.bytes)).issues!.map(({ id }) => id)).toEqual([...taken, '2', '3']);
	});

	it('leaves content it does not know in the part', async () => {
		const bytes = await drawingWithValidation(
			{ ...filterRules(['TRUE']), issues: [issue('1', ['1', '1'], ['0', '1'])] },
			{ pages },
		);
		const zip = await JSZip.loadAsync(bytes);
		const xml = (await part(bytes))
			.replace('<Issues>', '<Issues><Issue ID="x"><Later/></Issue>')
			.replace('</RuleSets>', '<Later A="1"><Deep>text</Deep></Later></RuleSets><Other/>')
			.replace('<Validation ', '<Validation xmlns:z="urn:z" z:mark="kept" ');
		zip.file('visio/validation.xml', xml);
		const edited = await check(await zip.generateAsync({ type: 'uint8array' }));
		const after = await part(edited.bytes);
		for (const kept of ['<Deep>text</Deep>', '<Other/>', 'z:mark="kept"', '<Later/>'])
			expect(after).toContain(kept);
		expect((await model(edited.bytes)).issues!.map((item) => item.target!.shapeId)).toEqual([
			'1',
			'2',
		]);
	});

	it('refuses an unknown rule, issue, page or shape, and a mixed transaction', async () => {
		const bytes = await drawingWithValidation(filterRules(['TRUE']), { pages });
		const found = (ruleId: string, issues: { pageId?: string; shapeId?: string }[]) =>
			apply(bytes, { type: 'record-validation', rules: [{ ruleSetId: '1', ruleId, issues }] });
		const missing = { code: 'EDIT_TARGET_NOT_FOUND' };
		await expect(found('2', [])).rejects.toMatchObject(missing);
		await expect(found('1', [{ pageId: '7' }])).rejects.toMatchObject(missing);
		await expect(found('1', [{ pageId: '0', shapeId: '9' }])).rejects.toMatchObject(missing);
		const ignore: VisioEdit = {
			type: 'ignore-validation',
			target: { issueId: '1' },
			ignored: true,
		};
		await expect(apply(bytes, ignore)).rejects.toMatchObject(missing);
		await expect(apply(bytes, ignore, { type: 'delete-page', pageId: '0' })).rejects.toMatchObject({
			code: 'EDIT_MIXED_VALIDATION_TRANSACTION',
		});
		for (const bad of [
			{ type: 'ignore-validation', target: { issueId: 'x' }, ignored: true },
			{ type: 'ignore-validation', target: { issueId: '1' } },
			{ type: 'enable-rule-set', ruleSetId: 1, enabled: true },
			{ type: 'record-validation', rules: [{ ruleSetId: '1', ruleId: '1' }] },
			{ type: 'record-validation', rules: [], validated: 'today' },
		])
			await expect(apply(bytes, bad as never)).rejects.toMatchObject({ code: 'INVALID_EDIT' });
	});

	it('switches a rule set off and on, leaving the default out', async () => {
		const bytes = await drawingWithValidation(filterRules(['TRUE']), { pages });
		const off = await apply(bytes, { type: 'enable-rule-set', ruleSetId: '1', enabled: false });
		expect((await model(off.bytes)).ruleSets![0]!.enabled).toBe(false);
		expect(await checkVisioValidationRules(off.bytes)).toEqual([]);
		const on = await apply(off.bytes, { type: 'enable-rule-set', ruleSetId: '1', enabled: true });
		expect(await part(on.bytes)).not.toContain('Enabled');
		expect(
			await apply(on.bytes, { type: 'enable-rule-set', ruleSetId: '1', enabled: true }),
		).toMatchObject({ changedParts: [] });
	});
});

describe('importing rule sets', () => {
	/** The drawing Visio copied from: its sets One (its page rule ignored) and Two (off). */
	async function source() {
		const zip = await JSZip.loadAsync(nativeValidation('ignore-ignored-rule'));
		const xml = (await zip.file('visio/validation.xml')!.async('string'))
			.replace("NameU='One'", "NameU='One' Description='imported'")
			.replace("NameU='Two'", "NameU='Two' Enabled='0'");
		zip.file('visio/validation.xml', xml);
		return zip.generateAsync({ type: 'uint8array' });
	}

	it('gives the rule sets and issues Visio saved after its own copy', async () => {
		const edited = await apply(nativeValidation('import-before'), {
			type: 'import-rule-sets',
			source: await source(),
		});
		const saved = await model(nativeValidation('import-after'));
		const { ruleSets, issues } = await model(edited.bytes);
		expect(ruleSets).toEqual(saved.ruleSets);
		expect(issues).toEqual(saved.issues);
	});

	it('adds the part to a drawing without one, and matches names in any case', async () => {
		const bytes = await fixture({ pages });
		const first = await apply(bytes, { type: 'import-rule-sets', source: await source() });
		expect([...first.changedParts].sort()).toEqual([
			'[Content_Types].xml',
			'visio/_rels/document.xml.rels',
			'visio/validation.xml',
		]);
		expect((await model(first.bytes)).ruleSets!.map((set) => [set.id, set.nameU])).toEqual([
			['1', 'One'],
			['2', 'Two'],
		]);
		const other = filterRules(['TRUE']);
		other.ruleSets![0]!.nameU = 'ONE';
		const again = await apply(first.bytes, {
			type: 'import-rule-sets',
			source: await drawingWithValidation(other),
		});
		expect((await model(again.bytes)).ruleSets!.map((set) => [set.id, set.nameU])).toEqual([
			['2', 'Two'],
			['3', 'ONE'],
		]);
	});

	it('gives no copy the number an older issue still names', async () => {
		const bytes = await drawingWithValidation(
			{ ...filterRules(['TRUE']), issues: [issue('1', ['7', '1'], ['0', '1'])] },
			{ pages },
		);
		const edited = await apply(bytes, { type: 'import-rule-sets', source: await source() });
		expect((await model(edited.bytes)).ruleSets!.map((set) => set.id)).toEqual(['1', '8', '9']);
	});

	it('refuses a drawing without rule sets, and one it cannot read', async () => {
		const bytes = await fixture({ pages });
		await expect(apply(bytes, { type: 'import-rule-sets', source: bytes })).rejects.toMatchObject({
			code: 'VALIDATION_NO_RULES',
		});
		await expect(
			apply(bytes, { type: 'import-rule-sets', source: new Uint8Array([1, 2, 3]) }),
		).rejects.toThrow();
	});
});
