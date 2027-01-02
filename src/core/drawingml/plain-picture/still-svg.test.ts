import { describe, expect, it } from 'vitest';
import { isStillSvg } from './still-svg';
import { utf8Markup } from './utf8-markup';

const svg = (content: string, attributes = '') =>
	`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"${attributes}>${content}</svg>`;
const FAR = 'https://pictures.test/p.png';

describe('an SVG file that is only a picture', () => {
	it.each([
		['shapes with a gradient', svg('<linearGradient id="a"/><rect fill="url(#a)"/>')],
		['a quoted reference', svg(`<rect style="fill:url( '#a' )"/>`)],
		['a picture in it', svg('<image xlink:href="data:image/png;base64,AAAA"/>')],
		['a copy of a part of it', svg('<use href="#a"/>')],
		['a style sheet', svg('<style>.a{fill:#fff;font-family:"A\\62 c"}</style>')],
		['what an editor notes', svg('<e:view xmlns:e="urn:editor" e:url="x"/><!-- made -->')],
		['a change of colour', svg('<rect><animate attributeName="fill" to="#fff"/></rect>')],
		['a declaration', `<?xml version="1.0" encoding="utf-8"?>\n${svg('')}`],
	])('may have %s', (_name, text) => {
		expect(isStillSvg(text)).toBe(true);
	});

	it.each([
		['a script', svg('<script/>')],
		['a script of another namespace', svg('<h:script xmlns:h="urn:x"/>')],
		['a page', svg('<foreignObject/>')],
		['an element of a page', svg('<h:img xmlns:h="http://www.w3.org/1999/xhtml"/>')],
		['an event', svg('<rect onclick="x"/>')],
		['a picture elsewhere', svg(`<image href="${FAR}"/>`)],
		['one named with an entity', svg('<image href="&#104;ttps://pictures.test/p.png"/>')],
		['one named without a scheme', svg('<image xlink:href="//pictures.test/p.png"/>')],
		['a picture that may have more in it', svg('<image href="data:image/svg+xml,x"/>')],
		['an address set later', svg(`<image><set attributeName="href" to="${FAR}"/></image>`)],
		['another base', svg('<use href="#a"/>', ' xml:base="https://pictures.test/"')],
		['a fill elsewhere', svg(`<rect style="fill:url(${FAR}#a)"/>`)],
		['one behind an entity', svg(`<rect style="fill:&#117;rl(${FAR}#a)"/>`)],
		['one behind a CSS escape', svg(`<style>rect{fill:\\75 rl(${FAR}#a)}</style>`)],
		['one in pieces', svg(`<style>rect{fill:ur<!-- -->l(${FAR}#a)}</style>`)],
		['one around an element', svg(`<style>rect{fill:ur<g>x</g>l(${FAR}#a)}</style>`)],
		['another style sheet', svg(`<style>@import "${FAR}"</style>`)],
		['a set of pictures', svg('', ` style="background:image-set('${FAR}' 1x)"`)],
		['a style sheet named before it', `<?xml-stylesheet href="${FAR}"?>${svg('')}`],
		['entities of its own', `<!DOCTYPE svg [<!ENTITY a "b">]>${svg('')}`],
		['another root', '<html xmlns="http://www.w3.org/1999/xhtml"/>'],
		['markup that is not whole', `${svg('')}<rect`],
	])('has not %s', (_name, text) => {
		expect(isStillSvg(text)).toBe(false);
	});

	it('names no other encoding, wherever in its declaration', () => {
		const declared = (between: string, name = 'iso-2022-jp') =>
			new TextEncoder().encode(
				`<?xml version="1.0"${between}encoding="${name}"?>${svg('<rect/>')}`,
			);
		expect(utf8Markup(declared(' '))).toBeUndefined();
		expect(utf8Markup(declared(' '.repeat(1200)))).toBeUndefined();
		expect(utf8Markup(declared(' '.repeat(2000), 'utf-8'))).toBeUndefined();
		expect(utf8Markup(declared(' data-encoding="utf-8" '))).toBeUndefined();
		expect(utf8Markup(declared(' ', 'UTF-8'))).toContain('<rect/>');
		// Not in the declaration.
		const text = svg('<text>encoding="iso-2022-jp"?></text>');
		expect(utf8Markup(new TextEncoder().encode(text))).toBe(text);
	});

	it('is read in one encoding', () => {
		const text = svg('<script/>');
		const wide = Uint8Array.from([...text].flatMap((char) => [char.charCodeAt(0), 0]));
		const utf8 = (source: string) => utf8Markup(new TextEncoder().encode(source));
		expect(utf8(text)).toBe(text);
		expect(utf8Markup(wide)).toBeUndefined();
		expect(utf8Markup(Uint8Array.of(0xff, 0xfe, ...wide))).toBeUndefined();
		expect(utf8Markup(Uint8Array.of(0x3c, 0x80))).toBeUndefined();
		expect(utf8(`<?xml version="1.0" encoding="utf-7"?>${text}`)).toBeUndefined();
		expect(utf8(`<?xml version="1.0" encoding="UTF-8"?>${text}`)).toBeDefined();
	});
});
