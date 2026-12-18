// Three people edit, undo and redo at random, with their changes delivered at once, late or after
// being offline. After every sync: all see one drawing, every package is sound, and whatever only
// one person touched is exactly as that person left it. Set VISIO_COLLAB_SEEDS (`from-to`) to run
// more than the few seeds a CI run has time for.
import { afterEach, describe, expect, it } from 'vitest';
import { createVsdx } from '../index';
import { type Link, linkedPeers, shown } from './test-support/linked-peers';
import { type Edit, type Facts, facts, generator, randomEdit } from './test-support/random-edits';

const PEOPLE = 3;
const ROUNDS = 8;
/** Seeds that once found a fault, and a few others. */
const FOUND = [
	4, 65, 205, 429, 594, 2099, 2996, 3296, 3913, 4579, 4683, 5844, 7429, 9252, 12342, 14031, 16099,
	18493, 18722, 20201,
];
const [from, to] = (process.env.VISIO_COLLAB_SEEDS ?? '').split('-').map(Number);
const seeds = from
	? Array.from({ length: (to ?? from) - from + 1 }, (_, i) => from + i)
	: [...FOUND, 1, 2, 3, 5];

let room: Awaited<ReturnType<typeof linkedPeers>> | undefined;
afterEach(() => {
	room?.destroy();
	room = undefined;
});

async function run(seed: number, released: ReadonlySet<number>): Promise<void> {
	const log: string[] = [];
	try {
		await play(seed, released, log);
	} catch (error) {
		if (error instanceof Error) error.message += `\nseed ${seed}\n${log.join('\n')}`;
		throw error;
	}
}

async function play(seed: number, released: ReadonlySet<number>, log: string[]): Promise<void> {
	const next = generator(seed);
	const here = (room = await linkedPeers(PEOPLE, await createVsdx(), released));
	/** What each person's undo and redo steps touch. */
	const history = here.peers.map(() => ({ undo: [] as Edit[], redo: [] as Edit[] }));
	let counter = 0;
	let before = await facts(here.peers[0]!.side.bytes);
	/** What a peer shows. A released client can break its own package until a repair arrives. */
	const look = async (who: number): Promise<Facts | undefined> => {
		const now = facts(here.peers[who]!.side.bytes);
		if (!released.has(who)) return now;
		return now.then(
			(f) => (f.faults.length ? undefined : f),
			() => undefined,
		);
	};
	const act = async (who: number, touched: Set<string>[]): Promise<void> => {
		const peer = here.peers[who]!;
		const steps = history[who]!;
		const roll = next(10);
		const kind = roll < 2 ? 'undo' : roll < 3 ? 'redo' : undefined;
		if (kind) {
			if (here.waiting(peer) || !steps[kind].length) return;
			const other = kind === 'undo' ? 'redo' : 'undo';
			const depth = () => [peer.binding.canUndo(), peer.binding.canRedo()];
			log.push(`${who} ${kind} ${steps[kind].at(-1)!.what}`);
			// A released client goes on to earlier steps when one does nothing.
			const done = await here.replay(peer, kind);
			const step = steps[kind].pop()!;
			if (done) steps[other].push(step);
			for (const name of step.writes) touched[who]!.add(name);
			if (released.has(who))
				while (steps[kind].length && !depth()[kind === 'undo' ? 0 : 1])
					for (const name of steps[kind].pop()!.writes) touched[who]!.add(name);
			return;
		}
		const now = await look(who);
		if (!now) return;
		const edit = randomEdit(now, `N${++counter}`, next);
		if (!edit) return;
		log.push(`${who} ${edit.what}`);
		// An edit that changes nothing (the front shape sent to the front) is no step.
		let added = false;
		const stop = peer.binding.onHistoryChange(() => (added = true));
		await here.edit(peer, { bytes: edit.change });
		stop();
		if (!added) return;
		steps.undo.push(edit);
		steps.redo = [];
		for (const name of edit.writes) touched[who]!.add(name);
	};
	for (let round = 0; round < ROUNDS; round++) {
		const mode: Link = (['live', 'offline', 'offline', 'late', 'late'] as const)[next(5)]!;
		log.push(`-- ${mode}`);
		const touched = here.peers.map(() => new Set<string>());
		let local: Facts[] = [];
		await here.apart(mode, async () => {
			if (mode === 'live') await act(next(PEOPLE), touched);
			else for (let n = 3 + next(4); n > 0; n--) await act(next(PEOPLE), touched);
			if (mode !== 'live')
				local = await Promise.all(here.peers.map(async (_, who) => (await look(who)) ?? before));
		});
		const after = await Promise.all(here.peers.map((peer) => facts(peer.side.bytes)));
		for (const peer of here.peers) expect(peer.errors).toEqual([]);
		for (const peer of here.peers) expect(shown(peer)).toEqual(shown(here.peers[0]!));
		for (const f of after) expect(f.faults).toEqual([]);
		expectUntouched(before, local, after, touched, released);
		before = after[0]!;
	}
}

/** Checks every shape that at most one person touched against what that person had. */
function expectUntouched(
	before: Facts,
	local: Facts[],
	after: Facts[],
	touched: Set<string>[],
	released: ReadonlySet<number>,
): void {
	if (!local.length) local = after;
	// A released client can still undo what others restored: only its absence proves anything.
	if ([...released].some((who) => touched[who]!.size)) return;
	const views = [before, ...local];
	const names = new Set(views.flatMap((f) => [...f.shapes.keys()]));
	const tell = (f: Facts, name: string) => {
		const s = f.shapes.get(name);
		return s && { ...s, id: '', rel: '' };
	};
	for (const name of names) {
		const around = new Set([name]);
		for (const f of views) {
			const shape = f.shapes.get(name);
			if (shape) for (const on of [`page:${shape.page}`, ...shape.groups]) around.add(on);
			// A group whose members someone else grouped at the same time goes.
			if (shape?.group)
				for (const other of f.shapes.values())
					if (other.groups.includes(name)) around.add(other.name);
		}
		const by = touched.flatMap((set, who) => ([...around].some((n) => set.has(n)) ? [who] : []));
		if (by.length > 1) continue;
		const view = by.length ? local[by[0]!]! : before;
		const want = tell(view, name);
		// Deleting the last member leaves an empty group, which goes.
		const empty = want?.group && ![...view.shapes.values()].some((s) => s.groups.includes(name));
		if (empty && after.every((f) => !f.shapes.has(name))) continue;
		for (const f of after) expect(tell(f, name), name).toEqual(want);
	}
}

describe('random edits by three people', () => {
	it.each(seeds)('seed %i', (seed) => run(seed, new Set()));
	it.each(seeds)('seed %i, one of them on a released client', (seed) =>
		run(seed, new Set([seed % 3])),
	);
});
