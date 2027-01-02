import { describe, expect, it } from 'vitest';

import { findReplaceBarView } from './find-replace-bar-view';
import type { FindReplaceProgress } from './find-replace-bar-view';

const progress = (
	over: {
		waiting?: number;
		missing?: boolean;
		replaceAllWaiting?: boolean;
		replaceAllMissed?: boolean;
	} = {},
): FindReplaceProgress => ({
	partial: { slides: [], waiting: over.waiting ?? 3, missing: over.missing ?? false },
	replaceAllWaiting: over.replaceAllWaiting ?? false,
	replaceAllMissed: over.replaceAllMissed ?? false,
});
const match = [{ readOnly: false }];

describe('findReplaceBarView', () => {
	it('is the plain bar for a whole deck', () => {
		expect(findReplaceBarView(match, 0)).toMatchObject({
			replaceCurrent: true,
			replaceAll: true,
			replaceAllKey: 'pptx.findReplace.replaceAll',
			noteKey: null,
		});
		expect(findReplaceBarView([], -1)).toMatchObject({ replaceCurrent: false, replaceAll: false });
	});

	it('says that slides are still coming, and takes Replace All without a match so far', () => {
		expect(findReplaceBarView([], -1, progress())).toMatchObject({
			replaceCurrent: false,
			replaceAll: true,
			waiting: false,
			noteKey: 'pptx.findReplace.slidesLoading',
		});
		expect(findReplaceBarView([{ readOnly: true }], 0, progress()).replaceAll).toBe(false);
	});

	it('turns Replace All into its own cancel while it waits', () => {
		expect(findReplaceBarView(match, 0, progress({ replaceAllWaiting: true }))).toMatchObject({
			replaceAll: true,
			waiting: true,
			replaceAllKey: 'pptx.findReplace.cancelReplaceAll',
			replaceAllLabelKey: 'pptx.findReplace.cancelReplaceAll',
			noteKey: 'pptx.findReplace.replaceAllWaiting',
		});
	});

	it('says that Replace All did not run', () => {
		expect(findReplaceBarView(match, 0, progress({ replaceAllMissed: true }))).toMatchObject({
			replaceAll: true,
			waiting: false,
			replaceAllKey: 'pptx.findReplace.replaceAll',
			noteKey: 'pptx.findReplace.replaceAllMissed',
		});
	});

	it('refuses Replace All on the part of a deck whose load failed', () => {
		expect(findReplaceBarView(match, 0, progress({ missing: true }))).toMatchObject({
			replaceCurrent: true,
			replaceAll: false,
			noteKey: 'pptx.findReplace.slidesMissing',
		});
	});
});
