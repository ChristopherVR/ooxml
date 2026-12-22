import JSZip from 'jszip';
import { expect, it } from 'vitest';

import type { PptxSlide } from '../../types';
import { archiveWithEditedPictures } from './save-picture-media';

const TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const rels = (...targets: string[]) =>
	`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${targets
		.map(
			(target, index) => `<Relationship Id="rId${index + 1}" Type="${TYPE}" Target="${target}"/>`,
		)
		.join('')}</Relationships>`;

it.each(['gif', 'webp', 'bmp', 'emf', 'png'])(
	'leaves a replaced %s picture out of the file, and one that is still used in it',
	async (extension) => {
		const zip = new JSZip();
		const slide = 'ppt/slides/slide1.xml';
		zip.file(slide, '<p:sld xmlns:p="p" xmlns:r="r"><p:pic r:embed="rId2"/></p:sld>');
		zip.file(
			'ppt/slides/_rels/slide1.xml.rels',
			rels(`../media/old.${extension}`, '../media/new.png', `../media/shared.${extension}`),
		);
		zip.file('ppt/slides/_rels/slide2.xml.rels', rels(`../media/shared.${extension}`));
		for (const name of [`old.${extension}`, 'new.png', `shared.${extension}`])
			zip.file(`ppt/media/${name}`, 'x');
		const slides = [
			{ id: slide, elements: [{ type: 'picture', imageDataEdited: true }] },
		] as unknown as PptxSlide[];
		const output = await archiveWithEditedPictures(zip, slides);
		expect(output.file(`ppt/media/old.${extension}`)).toBeNull();
		expect(output.file(`ppt/media/shared.${extension}`)).not.toBeNull();
		expect(output.file('ppt/media/new.png')).not.toBeNull();
		// The open deck keeps it: undo can still need it.
		expect(zip.file(`ppt/media/old.${extension}`)).not.toBeNull();
	},
);
