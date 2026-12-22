import { describe, expect, it } from 'vitest';

import { createStageVisits } from './stage-visits';

function stage(start: number) {
	let active = start;
	const shown: number[] = [];
	const go = (index: number) => {
		active = index;
		shown.push(index);
	};
	const visits = createStageVisits(() => active, go);
	return { visits, go, shown, active: () => active };
}

describe('createStageVisits', () => {
	it('restores the slide once, after the last capture', async () => {
		const { visits, go, shown } = stage(4);
		await visits.during(async () => {
			await visits.visit(0, async () => go(0));
			expect(visits.current()).toBe(4);
			await visits.visit(1, async () => go(1));
		});
		expect(shown).toStrictEqual([0, 1, 4]);
	});

	it('leaves the slide alone when the person moved, and returns to it after another capture', async () => {
		const moved = stage(4);
		await moved.visits.during(async () => {
			await moved.visits.visit(0, async () => moved.go(0));
			moved.go(2);
		});
		expect(moved.shown).toStrictEqual([0, 2]);
		const again = stage(4);
		await again.visits.during(async () => {
			await again.visits.visit(0, async () => again.go(0));
			again.go(2);
			await again.visits.visit(1, async () => again.go(1));
		});
		expect(again.active()).toBe(2);
	});

	it('keeps overlapping prints apart and restores the slide of the first', async () => {
		const { visits, go, shown, active } = stage(4);
		let release: () => void = () => {};
		const first = visits.during(() =>
			visits.visit(0, async () => {
				go(0);
				await new Promise<void>((resolve) => (release = resolve));
			}),
		);
		await Promise.resolve();
		expect(visits.current()).toBe(4);
		const second = visits.during(() => visits.visit(1, async () => go(1)));
		await Promise.resolve();
		expect(shown).toStrictEqual([0]);
		release();
		await Promise.all([first, second]);
		expect(shown).toStrictEqual([0, 1, 4]);
		expect(active()).toBe(4);
	});

	it('restores after a capture that fails', async () => {
		const { visits, go, active } = stage(3);
		await expect(
			visits.during(() =>
				visits.visit(0, async () => {
					go(0);
					throw new Error('capture');
				}),
			),
		).rejects.toThrow('capture');
		expect(active()).toBe(3);
	});
});
