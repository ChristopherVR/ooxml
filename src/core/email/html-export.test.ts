import { describe, expect, it } from 'vitest';
import { NEWSLETTER, OUTLOOK_REPLY } from './__fixtures__/issue-702';
import { exportEmailHtml } from './html-export';
import type { EmailMessage } from './model';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC',
	),
	(char) => char.charCodeAt(0),
);

const message = (html: string, overrides: Partial<EmailMessage> = {}): EmailMessage => ({
	format: 'eml',
	subject: 'Lunch <plans>',
	from: { name: 'Ann', address: 'ann@example.test' },
	to: [{ address: 'bob@example.test' }],
	cc: [],
	bcc: [{ address: 'secret@example.test' }],
	date: new Date('2024-03-05T14:30:00Z'),
	headers: [],
	body: { html },
	attachments: [
		{ name: 'pic.png', mimeType: 'image/png', bytes: PNG, contentId: 'pic@x', inline: true },
		{ name: 'menu.pdf', mimeType: 'application/pdf', bytes: new Uint8Array([1]), inline: false },
	],
	warnings: [],
	...overrides,
});

const body = async (html: string) => {
	const { html: document } = await exportEmailHtml(message(html));
	return document.slice(document.indexOf('<div class="ooxml-email-body">'));
};

describe('exportEmailHtml', () => {
	it('writes the header block, the body and a policy that loads nothing', async () => {
		const result = await exportEmailHtml(message('<p>Hello <b>team</b></p>'), {
			timeZone: 'UTC',
			heading: 'Ann Example',
		});
		const html = result.html;
		expect(html.startsWith('<!DOCTYPE html>')).toBe(true);
		expect(html).toContain(
			`content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; form-action 'none'; base-uri 'none'"`,
		);
		expect(html).toContain('<title>Lunch &lt;plans&gt;</title>');
		for (const field of [
			'Ann &lt;ann@example.test&gt;',
			'Tuesday, March 5, 2024',
			'bob@example.test',
			'menu.pdf',
			'Ann Example',
		])
			expect(html).toContain(field);
		expect(html).not.toContain('secret@example.test');
		expect(html).toContain('pic.png');
		expect(html).toContain('<p>Hello <b>team</b></p>');
		expect(result.report).toEqual({ body: 'html', omitted: [] });
		// The body does not show the picture, so it is listed.
		expect(result.attachments.map((attachment) => attachment.name)).toEqual([
			'pic.png',
			'menu.pdf',
		]);
	});

	it('lists every file but the pictures that the body shows', async () => {
		const names = async (html: string) =>
			(await exportEmailHtml(message(html))).attachments.map(({ name }) => name);
		expect(await names('<img src="cid:pic@x">')).toEqual(['menu.pdf']);
		for (const hidden of [
			'<!-- <img src="cid:pic@x"> -->',
			'<div style="display:none"><img src="cid:pic@x"></div>',
			'<img src="cid:pic@x" width="1" height="1">',
		])
			expect(await names(hidden)).toEqual(['pic.png', 'menu.pdf']);
	});

	it('inlines cid: pictures as data: URLs and drops remote ones for their description', async () => {
		const result = await exportEmailHtml(
			message('<img src="cid:pic@x" width="20"><img src="https://tracker.test/p.gif" alt="logo">'),
		);
		expect(result.html).toMatch(/<img width="20" src="data:image\/png;base64,[A-Za-z0-9+/=]+">/);
		expect(result.html).not.toContain('tracker.test');
		expect(result.html).toContain('[logo]');
		expect(result.report.omitted.map((entry) => entry.kind)).toEqual(['remote-picture']);
	});

	it('accounts for both embedded sources and repeated inline pictures under one budget', async () => {
		const data = 'data:image/png;base64,' + Buffer.from(PNG).toString('base64');
		const result = await exportEmailHtml(
			message(
				'<img src="cid:pic@x" alt="attached image"><img src="' +
					data +
					'" alt="embedded image"><img src="cid:pic@x" alt="repeated image">',
			),
			{ maxInlinePictureBytes: data.length * 2 },
		);
		expect(result.html.match(/<img /g)).toHaveLength(2);
		expect(result.html).toContain('[repeated image]');
		expect(result.report.omitted.map((entry) => entry.kind)).toEqual(['picture-budget']);
	});
	it('removes scripts and event handlers', async () => {
		const html = await body(
			'<script>alert(1)</script><p onclick="alert(2)" onmouseover=alert(3)>x</p><img src="cid:pic@x" onerror="alert(4)"><svg onload="alert(5)"><a href="#">s</a></svg>',
		);
		expect(html).not.toMatch(/alert|<script|<svg|onclick|onerror|onload|onmouseover/i);
		expect(html).toContain('<p>x</p>');
	});

	it('removes links that run code and keeps web, mail and telephone links', async () => {
		const html = await body(
			'<a href="javascript:alert(1)">a</a><a href=" jav&#x09;ascript:alert(1)">b</a><a href="data:text/html,x">c</a><a href="vbscript:x">d</a>' +
				'<a href="https://example.test/">e</a><a href="mailto:a@example.test">f</a><a href="tel:+1">g</a>',
		);
		expect(html).not.toMatch(/javascript|data:text|vbscript/i);
		expect(html).toContain('<a href="https://example.test/" rel="noopener noreferrer">e</a>');
		expect(html).toContain('href="mailto:a@example.test"');
		expect(html).toContain('href="tel:+1"');
	});

	it('removes remote content from styles and style sheets', async () => {
		const { html } = await exportEmailHtml(
			message(
				'<style>@import url(https://a.test/x.css); p{color:red;background:url(https://a.test/b.png)} .x{behavior:url(x.htc)} td p{color:red}</style>' +
					'<link rel="stylesheet" href="https://a.test/s.css"><p style="color:blue;background-image:url(&quot;https://a.test/i.png&quot;);width:expression(alert(1))">x</p>' +
					'<table background="https://a.test/t.png"><tr><td style="position:fixed;top:0">y</td></tr></table>',
			),
		);
		expect(html).not.toMatch(/a\.test|expression|@import|behavior|position:fixed|<link/i);
		expect(html).toContain('<p style="color:blue">x</p>');
		expect(html).toContain('.ooxml-email-body p { color:red }');
		expect(html).not.toContain('td p');
	});

	it('keeps the body in its own box, below the header it cannot paint over', async () => {
		const { html } = await exportEmailHtml(
			message(
				'<style>html{margin-top:-500px} body{overflow:visible!important;contain:none} p{z-index:9;filter:blur(1px)}</style>' +
					'<div style="translate:0 -400px;transform:translateY(-400px);rotate:5deg;scale:2;zoom:3;inset:0;inset-block-start:0;margin:-20px 0 0;margin-top:calc(0px - 9px);opacity:.5;float:left;color:red">x</div>',
			),
		);
		expect(html).toContain(
			'div.ooxml-email-body{position:relative!important;overflow:auto!important;contain:paint!important;isolation:isolate!important}',
		);
		const body = html.slice(html.indexOf('<div class="ooxml-email-body">'));
		expect(body).toContain('<div style="opacity:.5;float:left;color:red">x</div>');
		const sheet = html.slice(html.indexOf('@media print'), html.indexOf('</style>'));
		expect(sheet).not.toMatch(/margin|z-index|filter|!important/);
		expect(sheet).toContain('.ooxml-email-body { overflow:visible;contain:none }');
	});

	it('keeps the track lists of a grid, without repetitions no page needs', async () => {
		const style =
			'display:grid;grid-template-columns:repeat(auto-fit, minmax(200px, 1fr));gap:10px';
		const html = await body(
			`<div style="${style}">x</div><div style="grid-template-columns:repeat(99999, 1fr);width:min(1px, 2px);color:red">y</div>`,
		);
		expect(html).toContain(`<div style="${style}">x</div>`);
		expect(html).toContain('<div style="color:red">y</div>');
		for (const tracks of [
			'repeat(+9999999,1px)',
			'repeat(calc(9999999),1px)',
			'repeat (9999999,1px)',
			'[a]repeat(9999999,1px)',
			`repeat(999,${'1px '.repeat(100)})`,
			'repeat(600,1px) repeat(600,1px)',
		])
			expect(await body(`<p style="grid-template-columns:${tracks};color:red">z</p>`)).toContain(
				'<p style="color:red">z</p>',
			);
		for (const tracks of ['repeat(12,minmax(0,1fr)) 20px', '[a] repeat( auto-fill , 9px ) [b]'])
			expect(await body(`<p style="grid-template-columns:${tracks}">z</p>`)).toContain(tracks);
	});

	it('compacts link targets and refuses values with an open quote', async () => {
		const html = await body(
			'<a href=" https://exa mple.test/\tx ">a</a><p style="font-family:&quot;a;color:red">b</p><p style="font-family:\'A B\', &quot;C\'s&quot;">c</p>',
		);
		expect(html).toContain('href="https://example.test/x"');
		expect(html).toContain('<p>b</p>');
		expect(html).toContain("font-family:'A B', &quot;C's&quot;");
	});

	it('removes forms, frames, objects, base and meta elements', async () => {
		const html = await body(
			'<form action="https://a.test/"><input name="q" value="v"><button>Go</button><select><option>o</option></select><textarea>t</textarea></form>' +
				'<iframe src="https://a.test/"></iframe><object data="x.swf"></object><embed src="x"><base href="https://a.test/"><meta http-equiv="refresh" content="0;url=https://a.test/">' +
				'<video src="https://a.test/v.mp4"></video><audio src="x"></audio>',
		);
		expect(html).not.toMatch(
			/<(form|input|button|select|textarea|iframe|object|embed|base|meta|video|audio)\b/i,
		);
		expect(html).not.toContain('a.test');
		expect(html).toContain('Go');
	});

	it('keeps tables, backgrounds and classes of the issue 702 bodies', async () => {
		const news = await body(NEWSLETTER);
		expect(news).toContain(
			'<div style="margin:0;background:#eeeeee;font-family:Arial,sans-serif">',
		);
		expect(news).toContain('colspan="3"');
		expect(news).toContain('background:#00bb55');
		const reply = await exportEmailHtml(message(OUTLOOK_REPLY));
		expect(reply.html).toContain('.ooxml-email-body p.MsoNormal, .ooxml-email-body li.MsoNormal');
		expect(reply.html).not.toContain('30pt');
		expect(reply.html).toContain('<p class="Signature">Ben Example<br>Finance team</p>');
	});

	it('escapes text and attributes, drops ids and never lets a value end the style element', async () => {
		const { html } = await exportEmailHtml(
			message(
				'<style>p{font-family:"</style><script>x</script>"}</style><p id="x" title="&quot;><script>" class="ooxml-email-header a">1 &lt; 2</p>',
			),
		);
		expect(html).not.toContain('<script');
		expect(html).toContain('title="&quot;&gt;&lt;script&gt;"');
		expect(html).toContain('class="a"');
		expect(html).not.toContain('id="x"');
		expect(html).toContain('1 &lt; 2');
	});

	it('writes a plain-text body as preformatted text', async () => {
		const result = await exportEmailHtml(message('', { body: { text: 'a <b>\n  c' } }));
		expect(result.html).toContain('<pre class="ooxml-email-text">a &lt;b&gt;\n  c</pre>');
		expect(result.report.body).toBe('text');
	});
});

describe('noscript', () => {
	it('keeps the content sanitised, without the element', async () => {
		const { sanitizeEmailHtml } = await import('./html-sanitize');
		const { html } = sanitizeEmailHtml(
			'<noscript><p onclick="x()">Shown</p><script>bad()</script><img src=x onerror=y></noscript>',
			{ picture: () => undefined },
		);
		expect(html).toBe('<p>Shown</p>');
	});
});
