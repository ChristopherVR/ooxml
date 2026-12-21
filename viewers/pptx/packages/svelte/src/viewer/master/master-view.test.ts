import type { PptxSlideLayout, PptxSlideMaster } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { layoutToSlide, masterToSlide } from './master-view';

const layout = { path: 'layout-1.xml', name: 'Title', elements: [] } as unknown as PptxSlideLayout;
const master = {
	path: 'master-1.xml',
	name: 'Primary',
	elements: [],
	layouts: [layout],
} as unknown as PptxSlideMaster;

describe('master view projection', () => {
	it('projects masters and layouts into renderable slides', () => {
		expect(masterToSlide(master)).toMatchObject({ id: 'master-1.xml', elements: [] });
		expect(layoutToSlide(layout)).toMatchObject({ id: 'layout-1.xml', elements: [] });
	});
});
