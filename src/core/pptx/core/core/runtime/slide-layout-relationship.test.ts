import JSZip from 'jszip';
import { expect, it } from 'vitest';

import type { PptxSlide, XmlObject } from '../../types';
import { shareModel } from '../../utils/shared-model';
import { layoutInFile } from './slide-layout-relationship';

const path = (name: string) => `ppt/slideLayouts/${name}.xml`;
const layout = (name: string): XmlObject => ({ 'p:sldLayout': { 'p:cSld': { '@_name': name } } });
const layouts = new Map([
	[path('slideLayout1'), layout('Title Slide')],
	[path('slideLayout2'), layout('Two Content')],
]);
const zip = new JSZip();
for (const part of layouts.keys()) zip.file(part, '<x/>');
zip.file('ppt/vbaProject.bin', 'x');

const saved = (layoutPath: string, layoutName?: string, here: XmlObject[] = []) => {
	const slide = { id: 'ppt/slides/slide1.xml', elements: [], layoutPath, layoutName };
	return layoutInFile(shareModel(slide as unknown as PptxSlide), zip, layouts, here);
};

it('keeps the layout of a shared slide that this file has', () => {
	expect(saved(path('slideLayout2'), 'Title Slide')).toBe(path('slideLayout2'));
});

it('gives a shared slide a layout of this file when its own is not here', () => {
	const here = [
		{ '@_Type': 'http://example.com/slideLayout', '@_Target': '../slideLayouts/slideLayout2.xml' },
	];
	expect(saved(path('slideLayout9'), 'two content')).toBe(path('slideLayout2'));
	expect(saved(path('slideLayout9'), 'Other', here)).toBe(path('slideLayout2'));
	expect(saved(path('slideLayout9'), 'Other')).toBe(path('slideLayout1'));
});

it('never points a shared slide at a part that is no layout', () => {
	expect(saved('ppt/vbaProject.bin')).toBe(path('slideLayout1'));
	expect(saved('../../outside.xml')).toBe(path('slideLayout1'));
});
