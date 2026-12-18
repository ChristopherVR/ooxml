import { expect, it } from 'vitest';
import { parseVsdx } from '../parser';
import { nativeValidation } from '../validation-test-fixtures';
import { storedVisioDiagramIssues } from './diagram-check-stored';

it('names the target of document, page and shape issues Visio saved', async () => {
	const document = await parseVsdx(nativeValidation('ignore-ignored-issues'));
	const issues = storedVisioDiagramIssues(document);
	// Visio writes 4294967295 for no page and for no shape.
	expect(issues.filter((issue) => /\d{10}/.test(issue.message + issue.shapeId))).toEqual([]);
	expect(issues[0]).toMatchObject({
		pageId: '',
		shapeId: '',
		message: 'Document: Unknown',
		stored: { ignored: true, issueId: '6916', rule: { ruleSetId: '4', ruleId: '1' } },
	});
	expect(issues[1]).toMatchObject({ pageId: '0', shapeId: '', stored: { ignored: false } });
	expect(issues[2]).toMatchObject({ pageId: '0', shapeId: '37' });
});

it('shows the issues of an ignored rule as ignored', async () => {
	const document = await parseVsdx(nativeValidation('ignore-ignored-rule'));
	const page = storedVisioDiagramIssues(document).filter((issue) => issue.stored!.ruleIgnored);
	expect(page).toHaveLength(2);
	expect(page.every((issue) => issue.stored!.ignored)).toBe(true);
});
