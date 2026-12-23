// @vitest-environment jsdom
// Pictures a document only links to: requested when the host allows it, and never otherwise.
import { createFakeMeasurer, layoutDocumentModel } from 'ooxml-core/docx/layout';
import { describe, expect, it } from 'vitest';
import {
	externalRel,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	setUpEditors,
	textRun,
} from './__fixtures__/picture-stories';
import type { WordCustomization } from './customization';
import { linkedPictureElement } from './linked-picture';
import { EDITOR_LOCALES, translate } from './localization';
import { renderPrintLayout } from './print-layout';

setUpEditors();

const ADDRESS = 'https://pictures.example/logo.png';
const FRAME = { widthPx: 80, heightPx: 40, altText: 'Logo' };
const ALLOWED = { allowed: true, locale: 'en' } as const;

/** The editor with a document whose one picture is a link. */
async function open(customization?: WordCustomization) {
	const run = pictureRun({ id: 1, blipAttributes: 'r:link="rId1"' });
	const link = externalRel('rId1', 'image', ADDRESS);
	const opened = await openPackage(
		await packageOf({ body: paragraph(textRun('Logo: ') + run), bodyRels: link }),
	);
	if (customization) opened.editor.customization = customization;
	return opened;
}
const linkedIn = (root: ParentNode) => root.querySelector<HTMLElement>('.dve-linked-picture');

describe('linkedPictureElement', () => {
	it('requests nothing without permission, and says where the picture is', () => {
		const element = linkedPictureElement({ url: ADDRESS }, FRAME, { allowed: false, locale: 'en' });
		expect(element.querySelector('img')).toBeNull();
		expect(element.textContent).toBe('Linked picture (not downloaded)');
		expect(element.title).toBe(`This picture is linked to ${ADDRESS}.`);
		expect(element.style.width).toBe('80px');
	});

	it('draws the cropped picture without a referrer, and says when it cannot', () => {
		const element = linkedPictureElement(
			{ url: ADDRESS, crop: { cropLeft: 0.5 } },
			{ ...FRAME, transform: { rotation: 90 } },
			ALLOWED,
		);
		const image = element.querySelector('img')!;
		expect(image.src).toBe(ADDRESS);
		expect(image.getAttribute('referrerpolicy')).toBe('no-referrer');
		expect(image.alt).toBe('Logo');
		expect([image.style.left, image.style.width]).toEqual(['-80px', '160px']);
		expect(element.style.transform).toContain('rotate(90deg)');
		image.dispatchEvent(new Event('error'));
		expect(element.querySelector('img')).toBeNull();
		expect(element.textContent).toBe('The linked picture could not be loaded.');
	});

	it.each([
		'https://user:secret@pictures.example/a.png',
		'javascript:alert(1)',
		'file:///C:/a.png',
		'data:image/svg+xml,<svg/>',
		undefined,
	])('neither requests nor shows %s, which a shared room can hold', (url) => {
		const element = linkedPictureElement({ url } as never, FRAME, ALLOWED);
		expect(element.querySelector('img')).toBeNull();
		expect(element.title).toBe('');
		expect(element.outerHTML).not.toContain('secret');
	});

	it('gives its reasons in every language', () => {
		for (const locale of EDITOR_LOCALES.filter((each) => each !== 'en'))
			for (const text of [
				'Linked picture',
				'Linked picture (not downloaded)',
				'This picture is linked to {address}.',
				'The linked picture could not be loaded.',
			] as const)
				expect(translate(locale, text), `${locale}: ${text}`).not.toBe(text);
	});
});

describe('the editor with a linked picture', () => {
	it.each([undefined, {}, { allowExternalContent: false }])(
		'shows its frame and requests nothing with %o',
		async (customization) => {
			const { core, view } = await open(customization);
			expect(linkedIn(view.dom)?.textContent).toBe('Linked picture (not downloaded)');
			const pages = renderPrintLayout(
				layoutDocumentModel(core.model, createFakeMeasurer()),
				core.imageMedia.source,
			).element;
			expect(linkedIn(pages)?.classList.contains('dve-print-picture')).toBe(true);
			// The editing surface has separators of its own, images without an address.
			for (const root of [view.dom, pages]) expect(root.querySelector('img[src]')).toBeNull();
		},
	);

	it('draws it on the editing surface and on the page once the host allows it', async () => {
		const { core, editor, view } = await open();
		editor.customization = { allowExternalContent: true };
		expect(linkedIn(view.dom)?.querySelector('img')?.src).toBe(ADDRESS);
		const pages = renderPrintLayout(
			layoutDocumentModel(core.model, createFakeMeasurer()),
			core.imageMedia.source,
		).element;
		expect(linkedIn(pages)?.querySelector('img')?.src).toBe(ADDRESS);
		editor.customization = null;
		expect(linkedIn(view.dom)?.querySelector('img')).toBeNull();
	});

	it('keeps the link when the edited document is saved', async () => {
		const { view, save, errors } = await open({ allowExternalContent: true });
		view.dispatch(view.state.tr.insertText('Edited ', 1));
		const { zip } = await save();
		expect(await zip.file('word/document.xml')!.async('string')).toContain('r:link="rId1"');
		expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).toContain(
			`Target="${ADDRESS}" TargetMode="External"`,
		);
		expect(errors).toEqual([]);
	});
});
