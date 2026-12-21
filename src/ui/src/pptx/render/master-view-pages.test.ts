import { createDefaultHandoutMaster } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { ensureMasterViewPart, masterViewPageSize, masterViewPageSlide } from './master-view-pages';

const sizes = { slide: { width: 960, height: 540 }, notes: { width: 720, height: 960 } };
const target = (tab: 'slides' | 'notes' | 'handout') => ({
	tab,
	masterIndex: 0,
	layoutIndex: null,
});

describe('master view pages', () => {
	it('sizes the notes and handout masters by the notes page', () => {
		expect(masterViewPageSize('slides', sizes)).toEqual(sizes.slide);
		expect(masterViewPageSize('notes', sizes)).toEqual(sizes.notes);
		expect(masterViewPageSize('handout', { slide: sizes.slide })).toEqual({
			width: 720,
			height: 960,
		});
	});

	it('offers a default only for the missing part of the open tab', () => {
		const write = ensureMasterViewPart({ slideMasters: [] }, 'notes', sizes.notes);
		expect(write?.handoutMaster).toBeUndefined();
		expect(write?.notesMaster?.elements?.map((element) => element.placeholderType)).toEqual([
			'hdr',
			'dt',
			'sldimg',
			'body',
			'ftr',
			'sldnum',
		]);
		expect(ensureMasterViewPart({ slideMasters: [], ...write }, 'notes', sizes.notes)).toBeNull();
		expect(ensureMasterViewPart({ slideMasters: [] }, 'slides', sizes.notes)).toBeNull();
	});

	it('draws the handout slides behind the page without adding elements', () => {
		const handoutMaster = { ...createDefaultHandoutMaster(), slidesPerPage: 9 };
		const slide = masterViewPageSlide(
			{ slideMasters: [], handoutMaster },
			target('handout'),
			sizes,
		)!;
		expect(slide.elements).toEqual(handoutMaster.elements);
		const svg = decodeURIComponent(slide.backgroundImage!);
		expect(svg.match(/stroke-dasharray="1 3"/gu)).toHaveLength(9);
		expect(svg.match(/stroke-dasharray="4 3"/gu)).toHaveLength(4);
	});

	it('keeps a master picture background and refuses an unsafe colour', () => {
		const notesMaster = {
			path: 'ppt/notesMasters/notesMaster1.xml',
			elements: [],
			backgroundColor: '"><script>',
		};
		const plain = masterViewPageSlide({ slideMasters: [], notesMaster }, target('notes'), sizes)!;
		expect(decodeURIComponent(plain.backgroundImage!)).not.toContain('script');
		const picture = masterViewPageSlide(
			{ slideMasters: [], notesMaster: { ...notesMaster, backgroundImage: 'data:image/png,x' } },
			target('notes'),
			sizes,
		);
		expect(picture?.backgroundImage).toBe('data:image/png,x');
	});
});
