// @vitest-environment jsdom
/** The parts of a deck around its slides, in the open editor and in its undo steps. */
import { createPresentationFromOutline, PptxHandler } from 'ooxml-core/pptx';
import type { PptxData, PptxSection } from 'ooxml-core/pptx';
import { createVersionRewrite } from 'ooxml-core/pptx/editor/live';
import { partitionTemplateElements } from 'ooxml-core/pptx/editor/render/template-editing';
import { describe, expect, it } from 'vitest';

import { deckFieldsOf, versionFields } from './deck-fields';

async function setup(change: (data: PptxData) => Partial<PptxData>) {
	const bytes = await createPresentationFromOutline([{ title: 'One' }, { title: 'Two' }] as never);
	const data = await new PptxHandler().load(bytes.slice().buffer);
	const { slides, templateElementsBySlideId: templates } = partitionTemplateElements(data.slides);
	const open = { slides, templates };
	const rewrite = createVersionRewrite({
		before: open as never,
		next: open as never,
		open,
		isPart: () => false,
		adopted: () => undefined,
		background: () => undefined,
	});
	const was = deckFieldsOf(data, undefined);
	const now = deckFieldsOf({ ...data, ...change(data) }, undefined);
	return {
		was,
		now,
		step: (own: object = {}) =>
			versionFields({ rewrite, shown: { ...open, sections: [] } } as never, was, now, {
				...open,
				...was,
				...own,
			}),
		open,
	};
}

describe('the parts around the slides', () => {
	it('takes what others changed, and keeps the rest the same objects', async () => {
		const { was, now, step } = await setup(() => ({ coreProperties: { title: 'Theirs' } }));
		const own = { title: 'Mine' };
		const { fields } = step({ headerFooter: own });
		expect(fields.coreProperties).toBe(now.coreProperties);
		expect(fields.headerFooter).toBe(own);
		expect(fields.slideMasters).toBe(was.slideMasters);
	});

	it('leaves the captions of the presenter on when others change how the show is set up', async () => {
		const { step } = await setup(() => ({ presentationProperties: { loopContinuously: true } }));
		const { fields } = step({ presentationProperties: { showSubtitles: true } });
		expect(fields.presentationProperties).toMatchObject({
			loopContinuously: true,
			showSubtitles: true,
		});
	});

	it('brings what others changed to each undo step that records it', async () => {
		const { was, open, step } = await setup(() => ({
			coreProperties: { title: 'Theirs' },
			customProperties: [{ name: 'State', type: 'string', value: 'Theirs' }] as never,
		}));
		const own: PptxSection[] = [{ id: 's', name: 'Mine', slideIds: [] }];
		const recorded = {
			...open,
			coreProperties: structuredClone(was.coreProperties),
			customProperties: structuredClone(was.customProperties),
			sections: own,
		};
		const next = step().step(recorded);
		expect(next.coreProperties).toMatchObject({ title: 'Theirs' });
		expect(next.customProperties).toMatchObject([{ value: 'Theirs' }]);
		// Nobody else touched the sections, and this step records no tags.
		expect(next.sections).toBe(own);
		expect(next).not.toHaveProperty('tagCollections');
	});

	it('keeps the own value of a property others left alone', async () => {
		const { was, open, step } = await setup(({ coreProperties }) => ({
			coreProperties: { ...coreProperties, subject: 'Theirs' },
		}));
		const next = step().step({
			...open,
			coreProperties: { ...was.coreProperties, title: 'Mine' },
		});
		expect(next.coreProperties).toMatchObject({ title: 'Mine', subject: 'Theirs' });
	});
});
