import { describe, expect, it, vi } from 'vitest';

import {
	isPresentationMacroRunning,
	presentationMacrosIdle,
	presentationProjects,
	writePresentation,
} from './vba-save';

/** A presentation with a macro that runs until `end`. */
function running() {
	let end!: () => void;
	let idle: Promise<void> | undefined;
	const project = { runs: 0, whenIdle: () => idle };
	const start = () => {
		project.runs += 1;
		idle = new Promise((resolve) => {
			end = () => {
				idle = undefined;
				resolve();
			};
		});
	};
	start();
	const handler = {};
	presentationProjects.set(handler, project as never);
	return { handler, start, end: () => end() };
}
const turn = () => new Promise((resolve) => setTimeout(resolve));

describe('writing the presentation between its macros', () => {
	it('writes at once when none runs, also without a presentation', async () => {
		const write = vi.fn(async () => 'bytes');
		for (const handler of [undefined, null, {}]) {
			expect(isPresentationMacroRunning(handler)).toBe(false);
			expect(presentationMacrosIdle(() => handler)).toBeUndefined();
			const written = writePresentation(() => handler, write);
			expect(write).toHaveBeenCalledOnce();
			expect(await written).toBe('bytes');
			write.mockClear();
		}
	});

	it('waits for the macro, and for one that follows it', async () => {
		const { handler, start, end } = running();
		const write = vi.fn(async () => 'whole');
		const written = writePresentation(() => handler, write);
		await turn();
		expect(isPresentationMacroRunning(handler)).toBe(true);
		end();
		start();
		await turn();
		expect(write).not.toHaveBeenCalled();
		end();
		expect(await written).toBe('whole');
	});

	it('writes again what a macro changed during the write', async () => {
		const { handler, start, end } = running();
		end();
		let title = 'before';
		let finish!: () => void;
		const reading = new Promise<void>((resolve) => (finish = resolve));
		const write = vi.fn(async () => {
			const read = title;
			await reading;
			return read;
		});
		const written = writePresentation(() => handler, write);
		start();
		title = 'half';
		finish();
		await turn();
		expect(write).toHaveBeenCalledOnce();
		title = 'whole';
		end();
		expect(await written).toBe('whole');
	});

	it.each(['another presentation', 'none'])('rejects when %s is open afterwards', async (next) => {
		const { handler, end } = running();
		let open: object | null = handler;
		const write = vi.fn(async () => 'other');
		const results = Promise.allSettled([
			writePresentation(() => open, write),
			presentationMacrosIdle(() => open),
		]);
		open = next === 'none' ? null : running().handler;
		end();
		expect((await results).map(({ status }) => status)).toEqual(['rejected', 'rejected']);
		expect(write).not.toHaveBeenCalled();
	});
});
