import JSZip from 'jszip';
import { expect, it } from 'vitest';

import type { PptxSlide } from '../types';
import { layoutInFile } from './shared-layout';

const path = (name: string) => `ppt/slideLayouts/${name}.xml`;
const SLIDE = 'ppt/slides/slide1.xml';
const LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';

const zip = new JSZip();
zip.file(path('slideLayout1'), '<p:sldLayout><p:cSld name="Title Slide"/></p:sldLayout>');
zip.file(path('slideLayout2'), "<p:sldLayout><p:cSld name='Two &amp; Two'/></p:sldLayout>");
zip.file('ppt/vbaProject.bin', 'x');
zip.file(
	'ppt/slides/_rels/slide1.xml.rels',
	`<Relationships><Relationship Id="rId1" Type="${LAYOUT}" Target="../slideLayouts/slideLayout2.xml"/></Relationships>`,
);

const saved = (layoutPath: string, layoutName?: string, id = SLIDE) =>
	layoutInFile({ id, elements: [], layoutPath, layoutName } as unknown as PptxSlide, zip.files);

it('keeps the layout of a shared slide that this file has', async () => {
	await expect(saved(path('slideLayout2'), 'Title Slide')).resolves.toBe(path('slideLayout2'));
});

it('gives a shared slide a layout of this file when its own is not here', async () => {
	await expect(saved(path('slideLayout9'), 'two & two', 'x')).resolves.toBe(path('slideLayout2'));
	await expect(saved(path('slideLayout9'), 'Other')).resolves.toBe(path('slideLayout2'));
	await expect(saved(path('slideLayout9'), 'Other', 'x')).resolves.toBe(path('slideLayout1'));
});

it('never points a shared slide at a part that is no layout', async () => {
	await expect(saved('ppt/vbaProject.bin', undefined, 'x')).resolves.toBe(path('slideLayout1'));
	await expect(saved('../../outside.xml', undefined, 'x')).resolves.toBe(path('slideLayout1'));
});
