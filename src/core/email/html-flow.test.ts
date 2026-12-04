import { describe, expect, it } from 'vitest';
import { NEWSLETTER, OUTLOOK_REPLY } from './__fixtures__/issue-702';
import {
	emailHtmlBlocks,
	emailTextBlocks,
	type EmailBlock,
	type EmailParagraph,
} from './html-flow';

/** Every paragraph, depth first through boxes and table cells. */
function paragraphs(blocks: readonly EmailBlock[]): EmailParagraph[] {
	return blocks.flatMap((block) =>
		block.kind === 'paragraph'
			? [block]
			: block.kind === 'box'
				? paragraphs(block.blocks)
				: block.kind === 'table'
					? block.rows.flatMap((row) => row.cells.flatMap((cell) => paragraphs(cell.blocks)))
					: [],
	);
}

const textOf = (paragraph: EmailParagraph) =>
	(paragraph.marker ? `${paragraph.marker} ` : '') +
	paragraph.inlines
		.map((inline) =>
			inline.kind === 'text'
				? inline.text
				: inline.kind === 'break'
					? '|'
					: inline.kind === 'image'
						? '[img]'
						: '',
		)
		.join('');

const texts = (html: string) => paragraphs(emailHtmlBlocks(html).blocks).map(textOf);
const find = (blocks: readonly EmailBlock[], text: string) =>
	paragraphs(blocks).find((paragraph) => textOf(paragraph).includes(text))!;

describe('emailHtmlBlocks', () => {
	it('makes paragraphs, collapses white space and keeps line breaks', () => {
		expect(texts('<p>Hello\n   <b>big</b>  world</p><div>Two<br>lines</div>')).toEqual([
			'Hello big world',
			'Two|lines',
		]);
	});

	it('carries bold, italic, underline, colour and links on runs', () => {
		const [block] = emailHtmlBlocks(
			'<p><strong>B</strong><em>I</em><span style="text-decoration:underline;color:#ff0000">U</span><a href="https://example.test">L</a></p>',
		).blocks;
		expect(block?.kind === 'paragraph' && block.inlines).toEqual([
			{ kind: 'text', text: 'B', bold: true },
			{ kind: 'text', text: 'I', italic: true },
			{ kind: 'text', text: 'U', underline: true, color: 'FF0000' },
			{ kind: 'text', text: 'L', href: 'https://example.test', underline: true, color: '0563C1' },
		]);
	});

	it('keeps the space before a link or picture in the style of the text it came from', () => {
		const [block] = emailHtmlBlocks(
			'<p>see\n<a href="https://example.test">link</a> <u>now</u> <img src="cid:x"></p>',
		).blocks;
		expect(
			block?.kind === 'paragraph' &&
				block.inlines.map((inline) =>
					inline.kind === 'text' ? [inline.text, !!inline.underline] : inline.kind,
				),
		).toEqual([
			['see', false],
			[' ', false],
			['link', true],
			[' ', false],
			['now', true],
			[' ', false],
			'image',
		]);
	});

	it('numbers ordered lists and bullets unordered ones, nested by indent', () => {
		const flow = emailHtmlBlocks('<ol start="3"><li>a</li><li>b<ul><li>c</li></ul></li></ol>');
		expect(paragraphs(flow.blocks).map((block) => [block.marker, block.indent])).toEqual([
			['3.', 1],
			['4.', 1],
			[String.fromCharCode(0x2022), 2],
		]);
	});

	it('keeps preformatted lines, rules, pictures and headings', () => {
		const flow = emailHtmlBlocks(
			'<h2>Title</h2><pre>a  b\nc</pre><hr><img src="cid:x" width="40" alt="X">',
		);
		expect(flow.blocks[0]).toMatchObject({ heading: 2, size: 16.5 });
		expect(texts('<pre>a  b\nc</pre><hr><img src="cid:x">')).toEqual(['a  b|c', '[img]']);
		expect(flow.blocks.some((block) => block.kind === 'rule')).toBe(true);
		expect(flow.blocks.at(-1)).toMatchObject({
			inlines: [{ kind: 'image', src: 'cid:x', width: 40, alt: 'X' }],
		});
	});

	it('drops scripts, the head and hidden elements', () => {
		expect(
			texts(
				'<head><title>T</title><style>p{}</style></head><script>x()</script><p>a</p>' +
					'<div style="display:none">preheader</div><p style="mso-hide:all">b</p><span style="visibility:hidden">c</span>',
			),
		).toEqual(['a']);
	});

	it('keeps Outlook blank lines written as non-breaking spaces', () => {
		expect(texts('<p>a</p><p>&nbsp;</p><p>b</p><p> </p>')).toHaveLength(3);
	});

	it('bounds the tokens it reads', () => {
		const flow = emailHtmlBlocks('<p>x</p>'.repeat(1000), { maxTokens: 50 });
		expect(paragraphs(flow.blocks).length).toBeLessThan(20);
	});
});

describe('emailHtmlBlocks styles', () => {
	it('applies tag, class and tag.class rules by specificity, under the inline style', () => {
		const { blocks } = emailHtmlBlocks(
			'<style>p{color:#111111} .note{color:#222222;font-size:9pt} p.note{color:#333333} #x{font-weight:bold}</style>' +
				'<p>a</p><p class="note">b</p><p class="note" style="color:#444444">c</p><div class="note">d</div><p id="x">e</p>',
		);
		expect(find(blocks, 'a').inlines[0]).toMatchObject({ color: '111111' });
		expect(find(blocks, 'b').inlines[0]).toMatchObject({ color: '333333', size: 9 });
		expect(find(blocks, 'c').inlines[0]).toMatchObject({ color: '444444' });
		expect(find(blocks, 'd').inlines[0]).toMatchObject({ color: '222222' });
		expect(find(blocks, 'e').inlines[0]).toMatchObject({ bold: true });
	});

	it('gives elements of one kind the same cascade, shorthands and longhands in order', () => {
		const { blocks } = emailHtmlBlocks(
			'<style>p{color:#111111} .a{color:#222222} p{color:#333333} .a.b{font-weight:bold}</style>' +
				'<p class="a b">x</p><p class="b  a">y</p><p class="a">z</p><p>w</p>',
		);
		expect(find(blocks, 'x').inlines[0]).toMatchObject({ color: '222222', bold: true });
		expect(find(blocks, 'y').inlines[0]).toMatchObject({ color: '222222', bold: true });
		expect(find(blocks, 'z').inlines[0]).toMatchObject({ color: '222222' });
		expect(find(blocks, 'z').inlines[0]).not.toHaveProperty('bold', true);
		expect(find(blocks, 'w').inlines[0]).toMatchObject({ color: '333333' });
	});

	it('skips @media blocks and reports rules with combinators', () => {
		const flow = emailHtmlBlocks(
			'<style>@media (max-width:600px){p{color:#ff0000}} td p{color:#00ff00} p{color:#0000ff}</style><p>a</p>',
		);
		expect(find(flow.blocks, 'a').inlines[0]).toMatchObject({ color: '0000FF' });
		expect(flow.simplified.join(' ')).toContain('descendant');
	});

	it('reads font sizes and families from CSS units, keywords and <font>', () => {
		const { blocks } = emailHtmlBlocks(
			'<div style="font-size:16px;font-family:Georgia,serif"><p>a <span style="font-size:150%">b</span> <span style="font-size:.5em">c</span></p>' +
				'<p><font size="5" face="Courier New" color="#008000">d</font> <span style="font:bold 12pt Arial">e</span> <small>f</small></p></div>',
		);
		const run = (text: string) =>
			paragraphs(blocks)
				.flatMap((paragraph) => paragraph.inlines)
				.find((inline) => inline.kind === 'text' && inline.text.trim() === text);
		expect(run('a')).toMatchObject({ size: 12, family: 'Georgia, serif' });
		expect(run('b')).toMatchObject({ size: 18 });
		expect(run('c')).toMatchObject({ size: 6 });
		expect(run('d')).toMatchObject({
			size: 18,
			family: 'Courier New',
			monospace: true,
			color: '008000',
		});
		expect(run('e')).toMatchObject({ size: 12, family: 'Arial', bold: true });
		expect(run('f')).toMatchObject({ size: 10 });
	});

	it('turns the newsletter of issue 702 into a table with widths, backgrounds and a button', () => {
		const { blocks } = emailHtmlBlocks(NEWSLETTER);
		const body = blocks[0]!;
		expect(body).toMatchObject({ kind: 'box', style: { background: 'EEEEEE' } });
		const table = body.kind === 'box' ? body.blocks[0]! : body;
		expect(table).toMatchObject({
			kind: 'table',
			cellSpacing: 0,
			style: { background: 'FFFFFF', width: { pt: 450 }, align: 'center' },
		});
		if (table.kind !== 'table') throw new Error('not a table');
		expect(table.rows.map((row) => row.cells.map((cell) => cell.colSpan))).toEqual([
			[3],
			[1, 1, 1],
			[3],
			[3],
		]);
		const [left, middle, right] = table.rows[1]!.cells;
		expect(left).toMatchObject({
			style: { background: '00BB55', width: { pt: 150 }, padding: [9, 9, 9, 9] },
		});
		expect(middle!.blocks[0]).toMatchObject({ size: 9 });
		expect(right).toMatchObject({ style: { background: 'FFCC00' }, blocks: [{ align: 'right' }] });
		expect(table.rows[0]!.cells[0]).toMatchObject({
			style: { background: '1F4E79' },
			blocks: [
				{
					align: 'center',
					inlines: [{ text: 'Monthly update', color: 'FFFFFF', bold: true, size: 18 }],
				},
			],
		});
		const button = table.rows[2]!.cells[0]!.blocks[0]!;
		expect(button).toMatchObject({
			kind: 'paragraph',
			align: 'center',
			inlines: [
				{ kind: 'space', width: 12, background: '1F4E79' },
				{
					kind: 'text',
					text: 'Read more',
					color: 'FFFFFF',
					background: '1F4E79',
					backgroundPad: 6,
				},
				{ kind: 'space', width: 12, background: '1F4E79' },
			],
		});
		expect(button.kind === 'paragraph' && button.inlines[1]).not.toHaveProperty('underline');
	});

	it('reads the Outlook reply of issue 702: Mso classes, bordered table, separator, quote bar', () => {
		const { blocks } = emailHtmlBlocks(OUTLOOK_REPLY);
		expect(paragraphs(blocks).every((block) => !block.spaceBefore && !block.spaceAfter)).toBe(true);
		expect(find(blocks, 'Ben Example').inlines[0]).toMatchObject({ size: 9, color: '7F7F7F' });
		expect(find(blocks, '1,200.00').align).toBe('right');
		expect(find(blocks, 'Amount').align).toBe('right');
		const flat = (list: readonly EmailBlock[]): EmailBlock[] =>
			list.flatMap((block) => (block.kind === 'box' ? [block, ...flat(block.blocks)] : [block]));
		const table = flat(blocks).find((block) => block.kind === 'table');
		if (table?.kind !== 'table') throw new Error('no table');
		expect(table.collapse).toBe(true);
		expect(table.style.borders).toBeUndefined();
		const [header, amount] = table.rows[0]!.cells;
		expect(header!.style.background).toBe('D9D9D9');
		expect(header!.style.borders?.[0]).toEqual({ width: 1, color: 'A6A6A6', style: 'solid' });
		expect(amount!.style.borders?.[3]).toBeUndefined();
		const boxes = flat(blocks).filter((block) => block.kind === 'box');
		expect(boxes.some((box) => box.style.borders?.[0]?.color === 'E1E1E1')).toBe(true);
		const quote = boxes.find((box) => box.style.borders?.[3]);
		expect(quote).toMatchObject({ style: { marginLeft: 4.8, padding: [0, 0, 0, 6] } });
	});
});

describe('emailHtmlBlocks hostile markup', () => {
	it('bounds nesting, spans and table sizes', () => {
		const deep = emailHtmlBlocks(`${'<div style="padding:1px">'.repeat(20_000)}x`);
		let depth = 0;
		for (let list = deep.blocks; list[0]?.kind === 'box'; list = list[0].blocks) depth++;
		expect(depth).toBeLessThanOrEqual(48);
		const wide = emailHtmlBlocks(
			`<table><tr><td colspan="99999999">a</td>${'<td>b</td>'.repeat(500)}</tr></table>`,
		);
		const table = wide.blocks[0];
		expect(table?.kind === 'table' && table.rows[0]!.cells.length).toBeLessThanOrEqual(100);
		expect(table?.kind === 'table' && table.rows[0]!.cells[0]!.colSpan).toBe(100);
		const nested = emailHtmlBlocks(`${'<table><tr><td>'.repeat(40)}x`);
		expect(paragraphs(nested.blocks).map(textOf)).toEqual(['x']);
		expect(nested.simplified.join(' ')).toContain('nested too deep');
	});

	it('matches a sheet once per kind of element and stops at the work limit', () => {
		const universal = emailHtmlBlocks(
			`<style>${'*{color:#000;margin:1px}'.repeat(2000)}</style>${'<span>a</span>'.repeat(20_000)}`,
		);
		expect(universal.simplified.join(' ')).toContain('too large');
		const rules = Array.from({ length: 2000 }, (_, index) => `p.c${index},p{color:red}`);
		const body = Array.from({ length: 20_000 }, (_, index) => `<p class=u${index}>a</p>`);
		const started = performance.now();
		const distinct = emailHtmlBlocks(`<style>${rules.join('')}</style>${body.join('')}`);
		expect(performance.now() - started).toBeLessThan(3000);
		expect(distinct.blocks).toHaveLength(20_000);
		expect(distinct.simplified.join(' ')).toContain('too large');
	});

	it('reads a bounded number of style rules, in linear time', () => {
		const rules = Array.from({ length: 5000 }, (_, index) => `.c${index}{color:#00ff00}`).join('');
		const flow = emailHtmlBlocks(
			`<style>${rules}${'a'.repeat(300_000)}</style><p class="c4999">x</p><p class="c1">y</p>`,
		);
		expect(find(flow.blocks, 'x').inlines[0]).not.toHaveProperty('color');
		expect(find(flow.blocks, 'y').inlines[0]).toMatchObject({ color: '00FF00' });
	});
});

describe('emailTextBlocks', () => {
	it('keeps every line, blank ones included', () => {
		expect(emailTextBlocks('a\n\nb')).toHaveLength(3);
	});
});
