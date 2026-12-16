import { describe, expect, it } from 'vitest';
import { rtfBody } from './rtf-body';

const bytes = (text: string) => Uint8Array.from(text, (char) => char.charCodeAt(0));
// Spelled out so no tool reads the RTF Unicode escape as a JavaScript one.
const BACKSLASH = String.fromCharCode(92);

describe('rtfBody', () => {
	it('de-encapsulates HTML ([MS-OXRTFEX] \\fromhtml1), dropping the \\htmlrtf rendition', () => {
		const rtf = String.raw`{\rtf1\ansi\ansicpg1252\fromhtml1 \deff0{\fonttbl{\f0\fswiss Arial;}{\f1\fnil\fcharset204 Tahoma;}}
{\*\htmltag19 <html>}{\*\htmltag34 <body>}
{\*\htmltag64 <p>}\htmlrtf {\htmlrtf0 Caf\'e9 \{x\}\htmlrtf\par\htmlrtf0}\htmlrtf0
{\*\htmltag84 <b>}bold{\*\htmltag92 </b>}\htmlrtf\b0\htmlrtf0  ${BACKSLASH}u8364?{\f1 \'cf}
{\*\htmltag72 </p>}{\*\htmltag84 <img src="cid:a@b">}{\*\mhtmltag84 <img src="image001.png">}
{\*\htmltag58 </body>}{\*\htmltag27 </html>}}`;
		expect(rtfBody(bytes(rtf)).html).toBe(
			'<html><body><p>Café {x}<b>bold</b> €П</p><img src="cid:a@b"></body></html>',
		);
	});

	it('reads plain text from ordinary RTF', () => {
		const rtf = String.raw`{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red0\green0\blue0;}{\*\generator x;}\pard Hello\tab world\par Second\line line\par}`;
		expect(rtfBody(bytes(rtf)).text).toBe('Hello\tworld\nSecond\nline');
	});

	it('keeps the formatting of ordinary RTF as simple HTML', () => {
		const rtf = String.raw`{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fswiss Calibri;}{\f1\fmodern Courier New;}}
{\colortbl;\red255\green0\blue0;\red0\green0\blue255;}
\pard\sa200\fs22 Plain {\b bold} {\i\cf1 red italic} \ul under\ulnone  <&>\par
\pard\qc\li720{\fs32\cf2 Big blue}\par
\pard{\f1\strike code}{\v hidden}\line next\par}`;
		const body = rtfBody(bytes(rtf));
		expect(body.text).toBe('Plain bold red italic under <&>\nBig blue\ncode\nnext');
		const html = body.html!;
		expect(html).toContain('<p style="margin:0 0 10pt">');
		expect(html).toContain(
			'<span style="font-weight:bold;font-size:11pt;font-family:\'Calibri\'">bold</span>',
		);
		expect(html).toContain('font-style:italic;font-size:11pt;color:#ff0000');
		expect(html).toContain('text-decoration:underline;font-size:11pt');
		expect(html).toContain('&lt;&amp;&gt;');
		expect(html).toContain('<p style="margin:0 0 0;text-align:center;margin-left:36pt">');
		expect(html).toContain('font-size:16pt;color:#0000ff');
		expect(html).toContain(
			"text-decoration:line-through;font-size:11pt;font-family:'Courier New'\">code</span>",
		);
		expect(html).toContain('<br>next');
		expect(html).not.toContain('hidden');
	});

	it('reads text encapsulated with \\fromtext', () => {
		const rtf = String.raw`{\rtf1\ansi\fromtext {\fonttbl{\f0 Courier;}}\htmlrtf{\b}\htmlrtf0 Plain\par body}`;
		expect(rtfBody(bytes(rtf)).text).toBe('Plain\nbody');
	});

	it('throws on bytes that are not RTF', () => {
		expect(() => rtfBody(bytes('<html>'))).toThrow();
	});
});
