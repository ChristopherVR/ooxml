import { expect, it } from 'vitest';
import { loadDocx } from './index';
import { isGalleryStyle, listedStyles, styleDisplayName } from './style-list';
import { para, wordPackage } from './test-support/styles-numbering-fixture';

const style = (id: string, extra = '') =>
	`<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/>${extra}</w:style>`;

it('lists styles as Word 16 does: hidden ones out, by priority, aliases shown', async () => {
	// Word 16 COM on this document: Priority = uiPriority + 1 (1 without one); Semi, SemiUsed and
	// Hid have Visibility True (hidden) even though SemiUsed is applied; Alias reads "Alias,AL,Second".
	const styles =
		'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
		style('Zed') +
		style('Prio3', '<w:uiPriority w:val="3"/>') +
		style('Semi', '<w:semiHidden/>') +
		style('SemiUsed', '<w:semiHidden/><w:unhideWhenUsed/>') +
		style('Hid', '<w:hidden/>') +
		style('Alias', '<w:aliases w:val="AL,Second"/>') +
		style('Quick', '<w:qFormat/>');
	const { model } = await loadDocx(
		await wordPackage({ styles, body: para('x', '<w:pStyle w:val="SemiUsed"/>') }),
	);
	const listed = listedStyles(Object.values(model.paragraphStyles!.styles));
	expect(listed.map(styleDisplayName)).toEqual([
		'Alias,AL,Second',
		'Normal',
		'Quick',
		'Zed',
		'Prio3',
	]);
	expect(listed.filter((entry) => isGalleryStyle(entry, true)).map((entry) => entry.id)).toEqual([
		'Normal',
		'Quick',
	]);
});

it.each([
	['CommentText', 'annotation text', 'Comment Text'],
	['CommentReference', 'annotation reference', 'Comment Reference'],
	['CommentSubject', 'annotation subject', 'Comment Subject'],
])('displays %s under its native Word name only if built in', (id, name, display) => {
	expect(styleDisplayName({ id, name })).toBe(display);
	expect(styleDisplayName({ id, name, aliases: 'Alt' })).toBe(display + ',Alt');
	expect(styleDisplayName({ id, name, customStyle: true })).toBe(name);
});
