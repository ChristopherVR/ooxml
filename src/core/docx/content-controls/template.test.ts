// Optional controls, locks, flattening, reading nested controls back, headers and footers, nested
// tables, what is kept, and filling an already filled document again from its template.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { NS } from '../../xml/index';
import { documentParagraphs } from '../cell-blocks';
import type { Block, DocumentModel, TextRun } from '../model';
import { listFormFields } from '../form-fill-fields';
import { fillFormFields } from '../form-fill-write';
import { loadDocx } from '../parse';
import { fillContentControls, flattenContentControls, readContentControls } from './index';
import {
	cell,
	item,
	paragraph,
	run,
	saveAndReload,
	section,
	sdt,
	styled,
	table,
	template,
} from './test-fixture';

const texts = (blocks: readonly Block[]) =>
	documentParagraphs(blocks).map((entry) => entry.runs.map((r) => r.text).join(''));
const SUFFIX = { optionalSuffix: '_optional' };

describe('optional content controls', () => {
	const optional = () =>
		template(
			paragraph(run('Start')) +
				sdt(
					'notes_optional',
					paragraph(run('Notes: ') + sdt('notes', run('n'), '<w:showingPlcHdr/>')),
				) +
				sdt('extra_optional', paragraph(run('Static text'))) +
				paragraph(run('A') + sdt('inline_optional', run('i'), '<w:showingPlcHdr/>') + run('B')) +
				table(
					`<w:tr>${cell(paragraph(run('h')))}${cell(paragraph(run('h')))}</w:tr>` +
						`<w:tr>${cell(paragraph(sdt('row_optional', run('r'))))}${cell(paragraph(run('')))}</w:tr>`,
				) +
				paragraph(run('End')),
		);

	it('removes an optional control when it and every control inside it are empty', async () => {
		const loaded = await optional();
		const filled = fillContentControls(
			loaded.model,
			{ values: { notes: '', row_optional: ' ' } },
			SUFFIX,
		);
		expect(
			filled.results.filter((result) => result.status === 'removed').map((result) => result.tag),
		).toEqual(['notes_optional', 'extra_optional', 'inline_optional', 'row_optional']);
		const reopened = await saveAndReload(loaded, filled.model);
		expect(texts(reopened.model.blocks)).toEqual(['Start', 'AB', 'h', 'h', 'End']);
		expect(reopened.xml).not.toContain('<w:sdt>');
		expect(reopened.xml.match(/<w:tr>/g)).toHaveLength(1);
	});

	it('keeps an optional control when a control inside it has a value', async () => {
		const loaded = await optional();
		const filled = fillContentControls(
			loaded.model,
			{ values: { notes: 'hello', inline_optional: 'x' } },
			SUFFIX,
		);
		const reopened = await saveAndReload(loaded, filled.model);
		// The row's optional control keeps the text it has.
		expect(texts(reopened.model.blocks)).toEqual([
			'Start',
			'Notes: hello',
			'AxB',
			'h',
			'h',
			'r',
			'',
			'End',
		]);
		expect(filled.results).toContainEqual({
			tag: 'extra_optional',
			status: 'removed',
			story: 'body',
		});
		expect(filled.results).toContainEqual({ tag: 'notes_optional', status: 'kept', story: 'body' });
	});
});

describe('inline controls nested in inline controls', () => {
	const nested = () =>
		template(
			paragraph(
				run('To ') +
					sdt(
						'who_optional',
						run('Dear ') + sdt('name', run('N'), '<w:showingPlcHdr/>') + run('!'),
					) +
					run('.'),
			),
		);

	it('reads and fills the inner one, inside the outer one', async () => {
		const loaded = await nested();
		expect(readContentControls(loaded.model)).toEqual({ who_optional: 'Dear N!', name: '' });
		const filled = fillContentControls(loaded.model, { values: { name: 'Ada' } }, SUFFIX);
		expect(filled.results.map(({ tag, status }) => [tag, status])).toEqual([
			['name', 'filled'],
			['who_optional', 'kept'],
		]);
		const reopened = await saveAndReload(loaded, filled.model);
		expect(readContentControls(reopened.model)).toEqual({ who_optional: 'Dear Ada!', name: 'Ada' });
		const [block] = reopened.model.blocks;
		const inner = block!.type === 'paragraph' && block!.runs.find((r) => r.text === 'Ada')!;
		expect(inner && inner.outerContentControls?.map(({ tag }) => tag)).toEqual(['who_optional']);
	});

	it('fills the outer one as a whole, and removes it when what it holds is empty', async () => {
		const loaded = await nested();
		const whole = fillContentControls(loaded.model, { values: { who_optional: 'All' } }, SUFFIX);
		const reopened = await saveAndReload(loaded, whole.model);
		expect(texts(reopened.model.blocks)).toEqual(['To All.']);
		expect(reopened.xml.match(/<w:sdt>/g)).toHaveLength(1);
		const none = fillContentControls(loaded.model, { values: { name: '' } }, SUFFIX);
		expect(texts(none.model.blocks)).toEqual(['To .']);
	});

	it('keeps the formatting a value was given when the outer one is filled again', async () => {
		const loaded = await nested();
		const first = fillContentControls(loaded.model, { values: { name: 'Ada' } });
		const [block] = first.model.blocks;
		if (block?.type !== 'paragraph') throw new Error('paragraph');
		for (const r of block.runs) if (r.contentControl) r.bold = true;
		const again = fillContentControls(
			first.model,
			{ values: { who_optional: 'New' } },
			{ template: loaded.model, keepControlFormatting: true },
		);
		const [filled] = again.model.blocks;
		expect(filled?.type === 'paragraph' && filled.runs.find((r) => r.text === 'New')?.bold).toBe(
			true,
		);
	});
});

describe('locks, reading back and flattening', () => {
	it('sets locks by tag after filling, on nested and repeated controls', async () => {
		const loaded = await template(
			sdt(
				'group',
				paragraph(
					sdt('name', run('n')) + run(' ') + sdt('free', run('f'), '<w:lock w:val="sdtLocked"/>'),
				),
			),
		);
		const filled = fillContentControls(
			loaded.model,
			{ values: { name: 'Ada' } },
			{ lock: { group: 'sdtLocked', name: 'sdtContentLocked', free: 'none' } },
		);
		const reopened = await saveAndReload(loaded, filled.model);
		const xml = reopened.xml;
		expect(xml.match(/<w:lock w:val="sdtLocked"\/>/g)).toHaveLength(1);
		expect(xml.match(/<w:lock w:val="sdtContentLocked"\/>/g)).toHaveLength(1);
		const runs = documentParagraphs(reopened.model.blocks)[0]!.runs;
		expect(runs.find((r) => r.text === 'Ada')?.contentControl?.lock).toBe('sdtContentLocked');
		expect(runs.find((r) => r.text === 'f')?.contentControl?.lock).toBeUndefined();
		expect(reopened.model.blocks[0]?.contentControl?.lock).toBe('sdtLocked');
	});

	it('reads wrappers through to the controls inside them, table cells included', async () => {
		const loaded = await template(
			sdt(
				'outer',
				paragraph(run('Hi ') + sdt('inner', run('Ada'))) + sdt('deep', paragraph(run('Deep'))),
			) +
				table(
					`<w:tr>${cell(paragraph(sdt('cellText', run('C'))))}${cell(paragraph(run('x')))}</w:tr>`,
				) +
				paragraph(sdt('empty', run('Click here'), '<w:showingPlcHdr/>')),
		);
		expect(readContentControls(loaded.model)).toEqual({
			outer: 'Hi Ada\nDeep',
			inner: 'Ada',
			deep: 'Deep',
			cellText: 'C',
			empty: '',
		});
		expect(readContentControls(loaded.model, { prefix: 'de' })).toEqual({ deep: 'Deep' });
		expect(readContentControls(loaded.model, { as: 'html' }).outer).toBe(
			'<p>Hi Ada</p><p>Deep</p>',
		);
	});

	it('round trips: reading a filled document gives the values filled', async () => {
		const loaded = await template(
			sdt('rich', paragraph(run('r'))) +
				paragraph(sdt('plain', run('p'))) +
				table(`<w:tr>${cell(paragraph(sdt('cellV', run('c'))))}</w:tr>`),
		);
		const values = { rich: '<p><b>Bold</b> and <i>it</i></p>', plain: 'Just text', cellV: 'Cell' };
		const filled = fillContentControls(loaded.model, { values, html: ['rich'] });
		const reopened = await saveAndReload(loaded, filled.model);
		expect(readContentControls(reopened.model, { as: 'html' })).toEqual({
			rich: '<p><b>Bold</b> and <i>it</i></p>',
			plain: 'Just text',
			cellV: 'Cell',
		});
		expect(readContentControls(reopened.model)).toEqual({
			rich: 'Bold and it',
			plain: 'Just text',
			cellV: 'Cell',
		});
	});

	it('flattens every control into its content and drops hidden paragraphs', async () => {
		const loaded = await template(
			sdt('a', paragraph(run('Keep ') + sdt('b', run('this')))) +
				'<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r></w:p>' +
				table(sdt('row', `<w:tr>${cell(paragraph(sdt('c', run('cell'))))}</w:tr>`)) +
				paragraph(run('end')),
		);
		const flat = flattenContentControls(loaded.model, { removeHiddenParagraphs: true });
		const reopened = await saveAndReload(loaded, flat);
		expect(reopened.xml).not.toContain('<w:sdt');
		expect(texts(reopened.model.blocks)).toEqual(['Keep this', 'cell', 'end']);
		const kept = await saveAndReload(loaded, flattenContentControls(loaded.model));
		expect(texts(kept.model.blocks)).toContain('hidden');
	});
});

const rels = (...items: [id: string, type: string, target: string][]) =>
	`<Relationships xmlns="${NS.rels}">${items
		.map(
			([id, type, target]) =>
				`<Relationship Id="${id}" Type="${NS.r}/${type}" Target="${target}"/>`,
		)
		.join('')}</Relationships>`;

describe('stories, nested tables and what is kept', () => {
	it('fills controls in headers and footers', async () => {
		const loaded = await template(
			paragraph(sdt('body', run('b'))) +
				'<w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/></w:sectPr>',
			{
				'word/header1.xml': `<w:hdr xmlns:w="${NS.w}">${paragraph(sdt('head', run('h')))}</w:hdr>`,
				'word/footer1.xml': `<w:ftr xmlns:w="${NS.w}">${sdt('foot', paragraph(run('f')))}</w:ftr>`,
				'word/_rels/document.xml.rels': rels(
					['rH', 'header', 'header1.xml'],
					['rF', 'footer', 'footer1.xml'],
				),
			},
		);
		const filled = fillContentControls(loaded.model, {
			values: { body: 'B', head: 'H', foot: 'F' },
		});
		expect(filled.results.map((result) => [result.tag, result.story, result.slot])).toEqual([
			['body', 'body', undefined],
			['head', 'header', 'default'],
			['foot', 'footer', 'default'],
		]);
		const bytes = await loaded.save(filled.model);
		const zip = await JSZip.loadAsync(bytes);
		expect(await zip.file('word/header1.xml')!.async('string')).toContain('>H<');
		expect(await zip.file('word/footer1.xml')!.async('string')).toContain('>F<');
		expect(readContentControls((await loadDocx(bytes)).model)).toEqual({
			body: 'B',
			head: 'H',
			foot: 'F',
		});
	});

	it('fills a control in a table nested in a cell', async () => {
		const inner = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc>${paragraph(sdt('deep', run('D')))}</w:tc></w:tr></w:tbl>`;
		const loaded = await template(
			table(
				`<w:tr>${cell(paragraph(run('a')) + inner + paragraph(run('')))}${cell(paragraph(run('b')))}</w:tr>`,
			),
		);
		const filled = fillContentControls(loaded.model, { values: { deep: 'Nested' } });
		expect(filled.results).toEqual([{ tag: 'deep', status: 'filled', story: 'body' }]);
		const reopened = await saveAndReload(loaded, filled.model);
		expect(reopened.xml).toContain('>Nested<');
		expect(readContentControls(reopened.model)).toEqual({ deep: 'Nested' });
		// fillFormFields no longer refuses it either.
		const field = listFormFields(loaded.model).find((entry) => entry.tag === 'deep')!;
		expect(field).toMatchObject({ fillable: true });
		const form = fillFormFields(loaded.model, { [field.id]: 'By form' });
		expect(form.results).toEqual([{ id: field.id, ok: true, value: 'By form' }]);
		expect((await saveAndReload(loaded, form.model)).xml).toContain('>By form<');
	});

	it('keeps controls not named, bookmarks, comments and custom XML parts', async () => {
		const loaded = await template(
			`<w:p><w:commentRangeStart w:id="0"/>${run('Dear ')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>${sdt('name', run('n'))}<w:bookmarkStart w:id="1" w:name="anchor"/>${run('.')}<w:bookmarkEnd w:id="1"/>${sdt('other', run('untouched'))}</w:p>`,
			{
				'word/comments.xml': `<w:comments xmlns:w="${NS.w}"><w:comment w:id="0" w:author="Rev">${paragraph(run('check'))}</w:comment></w:comments>`,
				'word/_rels/document.xml.rels': rels(['rC', 'comments', 'comments.xml']),
				'customXml/item1.xml': '<data xmlns="urn:example"><id>42</id></data>',
			},
		);
		const filled = fillContentControls(loaded.model, { values: { name: 'Ada' } });
		const { xml, bytes } = await saveAndReload(loaded, filled.model);
		expect(xml).toContain('<w:commentReference w:id="0"/>');
		expect(xml).toContain('w:name="anchor"');
		expect(xml).toContain('untouched');
		const zip = await JSZip.loadAsync(bytes);
		expect(await zip.file('customXml/item1.xml')!.async('string')).toContain('<id>42</id>');
		expect(await zip.file('word/comments.xml')!.async('string')).toContain('check');
	});
});

describe('filling an already filled document', () => {
	const build = () =>
		template(
			paragraph(run('Invoice ') + sdt('number', run('#'))) +
				sdt('note_optional', paragraph(sdt('note', run('n'), '<w:showingPlcHdr/>'))) +
				sdt(
					'items',
					sdt(undefined, paragraph(sdt('item_template_name', run('i'))), item),
					section,
				) +
				table(
					`<w:tr>${cell(paragraph(run('Line')))}</w:tr>` +
						`<w:tr>${cell(paragraph(sdt('line_template_text', run('l'))))}</w:tr>`,
				) +
				paragraph(run('Thanks')),
		);
	const fill = (
		model: DocumentModel,
		values: Record<string, string>,
		names: string[],
		lines: string[],
		template?: DocumentModel,
	) =>
		fillContentControls(
			model,
			{
				values,
				repeat: { items: names.map((name) => ({ name })), line: lines.map((text) => ({ text })) },
			},
			{ ...SUFFIX, ...(template && { template }) },
		).model;

	it('gives the result of filling the template, with the text typed outside the controls', async () => {
		const loaded = await build();
		const first = await saveAndReload(
			loaded,
			fill(loaded.model, { number: '1', note: '' }, ['A', 'B', 'C'], ['x', 'y']),
		);
		expect(texts(first.model.blocks)).toEqual([
			'Invoice 1',
			'A',
			'B',
			'C',
			'Line',
			'x',
			'y',
			'Thanks',
		]);
		// The user types a paragraph of their own after the first line.
		const edited: DocumentModel = {
			...first.model,
			blocks: [
				first.model.blocks[0]!,
				{ type: 'paragraph', id: 'mine', runs: [{ text: 'Typed by hand' }] },
				...first.model.blocks.slice(1),
			],
		};
		const second = loadDocx(await (await loadDocx(first.bytes)).save(edited));
		const reloaded = await second;
		const refilled = fill(
			reloaded.model,
			{ number: '2', note: 'Paid' },
			['D'],
			['z'],
			loaded.model,
		);
		const result = await saveAndReload(reloaded, refilled);
		expect(texts(result.model.blocks)).toEqual([
			'Invoice 2',
			'Typed by hand',
			'Paid',
			'D',
			'Line',
			'z',
			'Thanks',
		]);
		const fresh = await saveAndReload(
			loaded,
			fill(loaded.model, { number: '2', note: 'Paid' }, ['D'], ['z']),
		);
		expect(readContentControls(result.model)).toEqual(readContentControls(fresh.model));
		expect(result.xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(1);
	});
});

describe('keeping the formatting of controls filled again', () => {
	const build = () =>
		template(
			paragraph(styled('Total', '<w:b/><w:color w:val="FF0000"/><w:u w:val="single"/>')) +
				paragraph(styled('Value', '<w:i/>')) +
				paragraph(run('A: ') + sdt('a', run('x'))) +
				sdt('b', paragraph(run('y'))) +
				sdt('c', paragraph(run('z'))) +
				sdt('d', paragraph(styled('w', '<w:i/>'))) +
				sdt('e', paragraph(run('v'))) +
				sdt('items', sdt(undefined, paragraph(sdt('item_template_name', run('i'))), item), section),
		);
	const props = ({ text: _text, ...rest }: TextRun) => rest;
	/** The runs of the control tagged `tag`: a block control's paragraphs or an inline control's. */
	const runsOf = (model: DocumentModel, tag: string) =>
		documentParagraphs(model.blocks).flatMap((entry) =>
			entry.contentControl?.tag === tag
				? entry.runs
				: entry.runs.filter((r) => r.contentControl?.tag === tag),
		);
	const values = (n: number) => ({ a: `${n}a`, b: `${n}b`, c: `${n}c`, d: `${n}d`, e: `${n}e` });
	const fill = (model: DocumentModel, n: number, names: string[], extra = {}) =>
		fillContentControls(
			model,
			{ values: values(n), repeat: { items: names.map((name) => ({ name })) } },
			extra,
		).model;

	/** The first fill, then the user's formatting: what a document filled again starts from. */
	async function formatted() {
		const loaded = await build();
		const first = await saveAndReload(loaded, fill(loaded.model, 1, ['A', 'B']));
		const [emphasis, other] = first.model.blocks
			.slice(0, 2)
			.map((block) => props((block as { runs: TextRun[] }).runs[0]!));
		const style = (runs: TextRun[]) => runs.map((r) => ({ ...r, ...emphasis }));
		const byTag: Record<string, (runs: TextRun[]) => TextRun[]> = {
			a: style,
			item_1_name: style,
			// Two runs with no formatting in common.
			b: (runs) => [...style(runs), { ...runs[0]!, ...other, text: ' more' }],
			// No run at all.
			d: () => [],
		};
		const blocks = first.model.blocks.flatMap((block): Block[] => {
			if (block.type !== 'paragraph') return [block];
			const tag = block.contentControl?.tag;
			// Missing from the document.
			if (tag === 'c') return [];
			// The same tag under another id: not the template's control.
			if (tag === 'e')
				return [
					{
						...block,
						runs: style(block.runs),
						contentControl: { ...block.contentControl!, id: '9' },
					},
				];
			const own = tag === undefined ? undefined : byTag[tag];
			if (own) return [{ ...block, runs: own(block.runs) }];
			const runs = block.runs.flatMap((r) => {
				const fn = byTag[r.contentControl?.tag ?? ''];
				return fn ? fn([r]) : [r];
			});
			return [{ ...block, runs }];
		});
		return {
			loaded,
			first,
			edited: { ...first.model, blocks },
			emphasis: emphasis!,
			other: other!,
		};
	}

	it('fills each control in the formatting its value had', async () => {
		const { loaded, first, edited, emphasis, other } = await formatted();
		const refilled = fill(edited, 2, ['C', 'D', 'E'], {
			template: loaded.model,
			keepControlFormatting: true,
		});
		const result = await saveAndReload(await loadDocx(first.bytes), refilled);
		const model = result.model;
		expect(runsOf(model, 'a')).toEqual([expect.objectContaining({ ...emphasis, text: '2a' })]);
		// Two runs with nothing in common: the template's formatting.
		const b = runsOf(model, 'b');
		expect(b).toEqual([expect.objectContaining({ text: '2b' })]);
		expect(b[0]).not.toMatchObject(emphasis);
		expect(b[0]).not.toMatchObject(other);
		// Every copy of the repeated item is formatted like the first copy was.
		for (const tag of ['item_1_name', 'item_2_name', 'item_3_name'])
			expect(runsOf(model, tag)).toEqual([expect.objectContaining(emphasis)]);
		// No run, missing, or matched to no template control: the template's formatting.
		expect(runsOf(model, 'd')).toEqual([expect.objectContaining({ ...other, text: '2d' })]);
		expect(runsOf(model, 'c')[0]).not.toMatchObject(emphasis);
		expect(runsOf(model, 'e')[0]).not.toMatchObject(emphasis);
		expect(readContentControls(model)).toMatchObject({ c: '2c', e: '2e', item_3_name: 'E' });
	});

	it('keeps the template formatting without the option', async () => {
		const { loaded, edited, emphasis } = await formatted();
		const model = fill(edited, 2, ['C'], { template: loaded.model });
		expect(runsOf(model, 'a')[0]).not.toMatchObject(emphasis);
		expect(runsOf(model, 'item_1_name')[0]).not.toMatchObject(emphasis);
	});

	it('keeps only the formatting every run with text of the value shares', async () => {
		const loaded = await template(
			sdt('a', paragraph(run('x'))) +
				sdt('b', paragraph(run('y'))) +
				sdt('c', paragraph(run('z'))) +
				paragraph(styled('Total', '<w:b/>')) +
				paragraph(styled('Value', '<w:color w:val="FF0000"/>')),
		);
		const data = (n: number) => ({
			values: { a: `<b>Label:</b> ${n}`, b: `${n}b`, c: `${n}c` },
			html: ['a'],
		});
		const first = await saveAndReload(loaded, fillContentControls(loaded.model, data(1)).model);
		const [bold, red] = first.model.blocks
			.slice(3)
			.map((block) => props((block as { runs: TextRun[] }).runs[0]!));
		const blocks = first.model.blocks.map((block): Block => {
			if (block.type !== 'paragraph') return block;
			const base = block.runs[0]!;
			const tag = block.contentControl?.tag;
			// All bold, with an unformatted space between the words: a run of spaces does not count.
			if (tag === 'b')
				return {
					...block,
					runs: [
						{ ...base, ...bold, text: 'All' },
						{ ...base, text: ' ' },
						{ ...base, ...bold, text: 'bold' },
					],
				};
			// All red, one word also bold.
			if (tag === 'c')
				return {
					...block,
					runs: [
						{ ...base, ...red, text: 'Red and ' },
						{ ...base, ...red, ...bold, text: 'bold' },
					],
				};
			return block;
		});
		const { model } = fillContentControls({ ...first.model, blocks }, data(2), {
			template: loaded.model,
			keepControlFormatting: true,
		});
		// A value filled as HTML keeps nothing: its label is bold from the new HTML only.
		const a = runsOf(model, 'a');
		expect(a.find((r) => r.text.includes('Label'))).toMatchObject(bold!);
		expect(a.find((r) => r.text.includes('2'))?.bold).toBeFalsy();
		expect(runsOf(model, 'b')).toEqual([expect.objectContaining({ ...bold, text: '2b' })]);
		const c = runsOf(model, 'c');
		expect(c).toEqual([expect.objectContaining({ ...red, text: '2c' })]);
		expect(c[0]!.bold).toBeFalsy();
	});

	it('keeps nothing for a control the new fill gives HTML', async () => {
		const loaded = await template(sdt('a', paragraph(run('x'))));
		const first = await saveAndReload(
			loaded,
			fillContentControls(loaded.model, { values: { a: '<b>Total</b>' }, html: ['a'] }).model,
		);
		expect(runsOf(first.model, 'a')).toEqual([expect.objectContaining({ bold: true })]);
		const again = (html: string[]) =>
			runsOf(
				fillContentControls(
					first.model,
					{ values: { a: 'Plain' }, html },
					{ template: loaded.model, keepControlFormatting: true },
				).model,
				'a',
			);
		expect(again(['a'])).toEqual([expect.objectContaining({ text: 'Plain' })]);
		expect(again(['a'])[0]!.bold).toBeFalsy();
		// As plain text, the bold an earlier HTML value gave the whole value counts as the user's.
		expect(again([])).toEqual([expect.objectContaining({ text: 'Plain', bold: true })]);
	});

	it('drops a property the template has that the user removed from the whole value', async () => {
		const loaded = await template(sdt('a', paragraph(styled('x', '<w:i/><w:sz w:val="28"/>'))));
		const first = await saveAndReload(
			loaded,
			fillContentControls(loaded.model, { values: { a: 'One' } }).model,
		);
		const blocks = first.model.blocks.map((block): Block => {
			if (block.type !== 'paragraph' || block.contentControl?.tag !== 'a') return block;
			// The user removes italic: the runs no longer have the property at all.
			return { ...block, runs: block.runs.map(({ italic: _italic, ...rest }) => rest) };
		});
		const again = (options: { keepControlFormatting?: boolean }) =>
			runsOf(
				fillContentControls(
					{ ...first.model, blocks },
					{ values: { a: 'Two' } },
					{ template: loaded.model, ...options },
				).model,
				'a',
			)[0]!;
		const fromTemplate = runsOf(loaded.model, 'a')[0]!;
		expect(fromTemplate.italic).toBe(true);
		const kept = again({ keepControlFormatting: true });
		expect(kept.italic).toBeUndefined();
		// What the user did not remove still comes from the template.
		expect(kept.fontSize).toBe(fromTemplate.fontSize);
		expect(again({}).italic).toBe(true);
	});

	it('formats every repeated table row like the first row', async () => {
		const loaded = await template(
			table(`<w:tr>${cell(paragraph(sdt('line_template_text', run('l'))))}</w:tr>`) +
				paragraph(styled('Total', '<w:b/>')),
		);
		const data = (lines: string[]) => ({
			values: {},
			repeat: { line: lines.map((text) => ({ text })) },
		});
		const first = await saveAndReload(
			loaded,
			fillContentControls(loaded.model, data(['A', 'B'])).model,
		);
		const bold = props((first.model.blocks.at(-1) as { runs: TextRun[] }).runs[0]!);
		// The user makes the first row's value bold.
		const blocks = first.model.blocks.map((block): Block => {
			if (block.type !== 'table') return block;
			const rows = block.rows.map((row) =>
				row.map((entry) => ({
					...entry,
					paragraphs: entry.paragraphs.map((p) => ({
						...p,
						runs: p.runs.map((r) =>
							r.contentControl?.tag === 'line_1_text' ? { ...r, ...bold } : r,
						),
					})),
				})),
			);
			return { ...block, rows };
		});
		const { model } = fillContentControls({ ...first.model, blocks }, data(['C', 'D', 'E']), {
			template: loaded.model,
			keepControlFormatting: true,
		});
		for (const [tag, text] of [
			['line_1_text', 'C'],
			['line_2_text', 'D'],
			['line_3_text', 'E'],
		] as const)
			expect(runsOf(model, tag)).toEqual([expect.objectContaining({ ...bold, text })]);
	});
});
