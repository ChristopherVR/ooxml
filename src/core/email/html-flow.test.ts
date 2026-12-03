import { describe, expect, it } from 'vitest';
import { emailHtmlBlocks, emailTextBlocks } from './html-flow';

const texts = (html: string) =>
	emailHtmlBlocks(html).blocks.map((block) =>
		block.kind === 'rule'
			? '---'
			: (block.marker ? `${block.marker} ` : '') +
				block.inlines
					.map((inline) =>
						inline.kind === 'text' ? inline.text : inline.kind === 'break' ? '|' : '[img]',
					)
					.join(''),
	);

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
			{ kind: 'text', text: 'L', href: 'https://example.test', underline: true },
		]);
	});

	it('numbers ordered lists and bullets unordered ones, nested by indent', () => {
		const flow = emailHtmlBlocks('<ol start="3"><li>a</li><li>b<ul><li>c</li></ul></li></ol>');
		const items = flow.blocks.flatMap((block) =>
			block.kind === 'paragraph' ? [[block.marker, block.indent]] : [],
		);
		expect(items).toEqual([
			['3.', 1],
			['4.', 1],
			[String.fromCharCode(0x2022), 2],
		]);
	});

	it('keeps preformatted lines, rules, pictures and headings', () => {
		const flow = emailHtmlBlocks(
			'<h2>Title</h2><pre>a  b\nc</pre><hr><img src="cid:x" width="40" alt="X">',
		);
		expect(flow.blocks[0]).toMatchObject({ heading: 2 });
		expect(texts('<pre>a  b\nc</pre><hr><img src="cid:x">')).toEqual(['a  b|c', '---', '[img]']);
		expect(flow.blocks.at(-1)).toMatchObject({
			inlines: [{ kind: 'image', src: 'cid:x', width: 40, alt: 'X' }],
		});
	});

	it('drops scripts, styles and the head, and reads tables row by row', () => {
		const flow = emailHtmlBlocks(
			'<head><title>T</title><style>p{}</style></head><script>x()</script><table><tr><td>a</td><td>b</td></tr><tr><td>c</td></tr></table>',
		);
		expect(texts('<script>x()</script><table><tr><td>a</td><td>b</td></tr></table>')).toEqual([
			`a${String.fromCharCode(0x2003)}b`,
		]);
		expect(flow.blocks).toHaveLength(2);
		expect(flow.simplified).toHaveLength(1);
	});

	it('keeps Outlook blank lines written as non-breaking spaces', () => {
		expect(texts('<p>a</p><p>&nbsp;</p><p>b</p><p> </p>')).toHaveLength(3);
	});

	it('bounds the tokens it reads', () => {
		const flow = emailHtmlBlocks('<b>x</b>'.repeat(1000), 50);
		expect(flow.blocks).toHaveLength(1);
	});
});

describe('emailTextBlocks', () => {
	it('keeps every line, blank ones included', () => {
		expect(emailTextBlocks('a\n\nb')).toHaveLength(3);
	});
});
