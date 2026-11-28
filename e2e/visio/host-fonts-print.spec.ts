import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { createVsdxFixture } from './fixture.mjs';
import { openDemo } from './demo-page';
import { fileBackstage } from './ribbon';

// #446: a host `FontFace` has no bytes to write into File > Print's frame, so the frame adds the
// host's own object to its `FontFaceSet` and draws the page's text with it.
const NS = 'http://schemas.microsoft.com/office/visio/2012/main';
const FAMILY = 'Host Fixture Serif';
const fontFile = () =>
	readFile(
		new URL(
			'../../src/core/docx/pdf-export/__fixtures__/fonts/NotoSerif-Regular.subset.ttf',
			import.meta.url,
		),
	);
const inch = (name: string, value: number, formula = '') =>
	`<Cell N="${name}" V="${value}" U="IN"${formula ? ` F="${formula}"` : ''}/>`;
const point = (name: string, points: number) => `<Cell N="${name}" V="${points / 72}" U="PT"/>`;

/** A shape with text in the host's family at 12 pt. */
async function textBox(): Promise<number[]> {
	const zip = await JSZip.loadAsync(await createVsdxFixture('unused'));
	zip.file(
		'visio/pages/page1.xml',
		`<PageContents xmlns="${NS}"><Shapes><Shape ID="1" Type="Shape">${inch('PinX', 4)}${inch('PinY', 7)}${inch('Width', 1)}${inch('Height', 0.5)}${inch('LocPinX', 0.5, 'Width*0.5')}${inch('LocPinY', 0.25, 'Height*0.5')}${['LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin'].map((name) => point(name, 4)).join('')}<Section N="Character"><Row IX="0"><Cell N="Font" V="${FAMILY}"/>${point('Size', 12)}<Cell N="Style" V="0"/></Row></Section><Section N="Geometry" IX="0"><Row T="RelMoveTo" IX="1"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row><Row T="RelLineTo" IX="2"><Cell N="X" V="1"/><Cell N="Y" V="0"/></Row><Row T="RelLineTo" IX="3"><Cell N="X" V="1"/><Cell N="Y" V="1"/></Row><Row T="RelLineTo" IX="4"><Cell N="X" V="0"/><Cell N="Y" V="1"/></Row><Row T="RelLineTo" IX="5"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row></Section><Text>Process</Text></Shape></Shapes></PageContents>`,
	);
	return [...(await zip.generateAsync({ type: 'uint8array' }))];
}

test('File > Print draws with a FontFace the host supplied', async ({ page }) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	const drawing = await textBox();
	const font = [...(await fontFile())];
	await viewer.evaluate(
		async (node, [drawing, font, family]) => {
			const element = node as VisioViewerElement;
			const face = new FontFace(family as string, new Uint8Array(font as number[]));
			await face.load();
			(window as unknown as { hostFace: FontFace }).hostFace = face;
			element.fonts = [face];
			await element.load(new Uint8Array(drawing as number[]), 'text-width.vsdx');
		},
		[drawing, font, FAMILY] as const,
	);
	await page.evaluate((family) => {
		const host = window as unknown as {
			hostFace: FontFace;
			printed?: { inSet: boolean; withFace: number; withoutFace: number };
		};
		new MutationObserver((records, observer) => {
			for (const record of records)
				for (const node of record.addedNodes) {
					if (!(node instanceof HTMLIFrameElement)) continue;
					observer.disconnect();
					const view = node.contentWindow!;
					view.print = () => {
						const doc = node.contentDocument!;
						const text = [...doc.querySelectorAll('text')].find((item) =>
							item.textContent?.includes('Process'),
						)!;
						const measure = () => text.getBBox().width;
						const withFace = measure();
						const stack = view.getComputedStyle(text.querySelector('tspan') ?? text).fontFamily;
						const style = doc.createElement('style');
						style.textContent = `text, tspan { font-family: ${stack
							.split(',')
							.filter((name) => name.trim().replace(/^["']|["']$/g, '') !== family)
							.join(',')} !important }`;
						doc.head.append(style);
						const withoutFace = measure();
						style.remove();
						host.printed = { inSet: [...doc.fonts].includes(host.hostFace), withFace, withoutFace };
					};
				}
		}).observe(document.body, { childList: true });
	}, FAMILY);
	await fileBackstage(viewer, 'print');
	await viewer.locator('[data-backstage-action="print"]').first().click();
	const printed = () =>
		page.evaluate(
			() =>
				(
					window as unknown as {
						printed?: { inSet: boolean; withFace: number; withoutFace: number };
					}
				).printed ?? null,
		);
	await expect.poll(printed).not.toBeNull();
	const drawn = (await printed())!;
	expect(drawn.inSet).toBe(true);
	// "Process" at 12 pt: the substitute draws it at least 1% wider or narrower.
	expect(Math.abs(drawn.withFace / drawn.withoutFace - 1)).toBeGreaterThan(0.01);
});
