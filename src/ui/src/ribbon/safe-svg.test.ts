// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { parseSvgPreview } from './safe-svg';

const NS = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"';

it('strips every script-capable URL and event handler, keeping picture data', () => {
	const svg = `<svg ${NS} onload="x"><a href="vbscript:x"/><a href="java&#9;script:x"/><a href=" JAVASCRIPT:x"/><a href="data:text/html,x"/><image href="data:image/png;base64,AA=="/><image xlink:href="pic.png" onerror="x"/></svg>`;
	const root = parseSvgPreview(document, svg)!;
	const attrs = [root, ...root.querySelectorAll('*')].flatMap((node) =>
		Array.from(node.attributes, (a) => `${a.name}=${a.value}`),
	);
	expect(attrs.filter((a) => !a.startsWith('xmlns'))).toEqual([
		'href=data:image/png;base64,AA==',
		'xlink:href=pic.png',
	]);
});
