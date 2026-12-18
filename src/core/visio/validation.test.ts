import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import {
	VISIO_VALIDATION_LIMITS,
	visioValidationFromXml,
	writeVisioValidation,
	type VisioValidation,
} from './validation';
import { checkVisioDiagram } from './ui/diagram-check';

// Saved by Visio 16 (scripts/office/visio/record-visio-validation.ps1): two rule sets, one hidden
// and disabled, shape, page and document rules, and one shape issue the user ignored.
const drawing = () =>
	new Uint8Array(readFileSync(new URL('./__fixtures__/validation-native.vsdx', import.meta.url)));
const part = async (bytes: Uint8Array) =>
	new TextDecoder().decode(
		await (await VisioPackage.open(bytes)).readBytes('visio/validation.xml'),
	);
const read = (xml: string) => visioValidationFromXml(parseXml(xml).documentElement);
const wrap = (body: string) =>
	`<Validation xmlns='http://schemas.microsoft.com/office/visio/2012/main'>${body}</Validation>`;

const expected: VisioValidation = {
	properties: { lastValidated: '2026-12-16T20:48:59', showIgnored: true },
	ruleSets: [
		{
			id: '1',
			name: 'Checks & Rules',
			nameU: 'Checks & "Rules"',
			description: 'Rules <for> tests',
			flags: {},
			rules: [
				{
					id: '1',
					nameU: 'NoText',
					category: 'Text',
					description: 'Shape has no text',
					filter: 'OneD=FALSE',
					test: 'FALSE',
				},
				{
					id: '2',
					nameU: 'PageRule',
					category: 'Page',
					description: 'Manual page issue',
					target: 1,
					filter: '',
					test: 'TRUE',
				},
			],
		},
		{
			id: '2',
			nameU: 'HiddenSet',
			enabled: false,
			flags: { hidden: true },
			rules: [{ id: '1', nameU: 'Doc', description: 'doc rule', target: 2, filter: '', test: '' }],
		},
	],
	issues: [
		{
			id: '1',
			ignored: true,
			target: { pageId: '0', shapeId: '2' },
			rule: { ruleSetId: '1', ruleId: '1' },
		},
	],
};

describe('Visio validation part', () => {
	it('exposes the rule sets and issues Visio saved through the document model', async () => {
		const document = await parseVsdx(drawing());
		expect(document.validation).toEqual(expected);
	});
	it('writes the part back byte for byte', async () => {
		const xml = await part(drawing());
		expect(writeVisioValidation(read(xml))).toBe(xml);
	});
	it('round-trips every modelled field and unknown attributes', () => {
		const xml = wrap(
			`<ValidationProperties ShowIgnored='0' Extra='e'/><RuleSets><RuleSet ID='7' Enabled='1' Future='x &amp; y'><Rule ID='3' RuleTarget='0' Category='&apos;quoted&apos;'><RuleFilter>STRSAME(Name,"a&lt;b")</RuleFilter></Rule></RuleSet></RuleSets><Issues><Issue ID='4'><RuleInfo RuleSetID='7' RuleID='3'/></Issue><Issue ID='5' Ignored='0'><IssueTarget PageID='4'/></Issue></Issues>`,
		);
		const model = read(xml);
		expect(model.ruleSets![0]!.other).toEqual({ Future: 'x & y' });
		expect(model.ruleSets![0]!.rules[0]).toEqual({
			id: '3',
			target: 0,
			category: "'quoted'",
			filter: 'STRSAME(Name,"a<b")',
		});
		expect(model.issues).toEqual([
			{ id: '4', rule: { ruleSetId: '7', ruleId: '3' } },
			{ id: '5', ignored: false, target: { pageId: '4' } },
		]);
		expect(read(writeVisioValidation(model))).toEqual(model);
		expect(read(writeVisioValidation({}))).toEqual({});
		expect(writeVisioValidation({ issues: [] })).toContain('<Issues/>');
	});
	it('skips entries without a numeric ID and bounds the part', () => {
		expect(read(wrap(`<RuleSets><RuleSet ID='x'/><RuleSet ID='2'/></RuleSets>`)).ruleSets).toEqual([
			{ id: '2', rules: [] },
		]);
		const many = `<Issue ID='1'/>`.repeat(VISIO_VALIDATION_LIMITS.issues + 1);
		expect(() => read(wrap(`<Issues>${many}</Issues>`))).toThrow(RangeError);
	});
	it('keeps the part unchanged through an unrelated edit', async () => {
		const before = await part(drawing());
		const result = await editVsdx(drawing(), [
			{ type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 4 },
		]);
		expect(await part(result.bytes)).toBe(before);
		expect((await parseVsdx(result.bytes)).validation).toEqual(expected);
	});
	it('lists the stored issues in Check Diagram after its own checks', async () => {
		const document = await parseVsdx(drawing());
		const stored = checkVisioDiagram(document).filter((issue) => issue.stored);
		expect(stored).toEqual([
			expect.objectContaining({
				id: 'stored:1',
				pageId: '0',
				shapeId: '2',
				message: expect.stringMatching(/: Shape has no text$/),
				stored: {
					ruleSetName: 'Checks & Rules',
					issueId: '1',
					rule: { ruleSetId: '1', ruleId: '1' },
					ruleIgnored: false,
					ruleName: 'NoText',
					ignored: true,
					hidden: false,
				},
			}),
		]);
		expect(checkVisioDiagram(document, { storedIssues: false }).some((i) => i.stored)).toBe(false);
	});
});
