import { describe, expect, it, vi } from 'vitest';
import { questionBeforeChoosing } from './replace-question';

function open(dirty: boolean, answers: boolean[] = []) {
	const state = { dirty, version: 0 };
	const ask = vi.fn(async () => answers.shift() ?? true);
	const document = { mayLose: () => state.dirty, version: () => String(state.version), ask };
	const edit = () => {
		state.dirty = true;
		state.version++;
	};
	return { ask, document, edit };
}

describe('questionBeforeChoosing', () => {
	it('does not ask about a document without changes', async () => {
		const { ask, document } = open(false);
		expect(await (await questionBeforeChoosing(document))!()).toBe(true);
		expect(ask).not.toHaveBeenCalled();
	});

	it('asks once while nothing changes after the answer', async () => {
		const { ask, document } = open(true);
		expect(await (await questionBeforeChoosing(document))!()).toBe(true);
		expect(ask).toHaveBeenCalledTimes(1);
	});

	it.each([true, false])('asks about an edit made while the file is chosen (%s)', async (dirty) => {
		const { ask, document, edit } = open(dirty, dirty ? [true, false] : [false]);
		const check = await questionBeforeChoosing(document);
		edit();
		expect(await check!()).toBe(false);
		expect(ask).toHaveBeenCalledTimes(dirty ? 2 : 1);
	});

	it('gives no check when the document is kept', async () => {
		expect(await questionBeforeChoosing(open(true, [false]).document)).toBeUndefined();
	});
});
