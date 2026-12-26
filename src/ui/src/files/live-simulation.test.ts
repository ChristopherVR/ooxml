// Several editors on one stored file, with the real storage session, for a few hundred seeds.
// `LIVE_SEEDS=5000 LIVE_FIRST=1` runs more of them; a seed that fails prints what happened.
import { createStorageSession } from 'ooxml-core/embedding';
import { createShowGate } from '../pptx/render/show-updates';
import {
	decode,
	saveAndAsk,
	simulate,
	SimulatedEditor,
	World,
	type Person,
	type WorldOptions,
} from './__fixtures__/live-simulation';

const { LIVE_SEEDS = '150', LIVE_FIRST = '1' } = process.env;

function person(world: World, who: string): Person {
	const { opened } = world;
	const { storage } = createStorageSession(world.provider(who), opened, { live: true });
	const meta = { fileName: 'Plan.xlsx', mimeType: '', reason: 'save', merge: world.merge } as const;
	const editor = new SimulatedEditor(
		world,
		who,
		decode(opened.bytes),
		{
			live: storage.live!,
			save: (bytes) => storage.save(bytes, { ...meta, isAutomatic: true }),
		},
		world.options.hasShows ? createShowGate : undefined,
	);
	return {
		editor,
		save: () =>
			saveAndAsk(world, editor, (bytes, choices) => storage.save(bytes, { ...meta, choices })),
	};
}

/** How many versions arrived during a show, over all seeds. */
let updates = 0;

async function run(seed: number, options: WorldOptions): Promise<string[]> {
	const world = new World(seed, options);
	world.clock.install();
	try {
		const people = ['u', 'v', 'w'].slice(0, world.between(2, 3)).map((who) => person(world, who));
		const wrong = await simulate(world, people);
		for (const { editor } of people) updates += editor.updates;
		if (wrong.length && process.env.LIVE_LOG) console.log(world.log.join('\n'));
		return wrong;
	} finally {
		world.clock.restore();
	}
}

// Its code loads once, in real time.
beforeAll(async () => {
	const world = new World(0);
	world.isTroubled = false;
	const session = createStorageSession(world.provider('x'), world.opened, { live: true });
	await session.storage.live!.pull(undefined);
});

it.each([
	['answers', {}],
	['loses answers', { hasLostAnswers: true }],
	['shows of it follow', { hasShows: true }],
	['loses answers while shows follow', { hasShows: true, hasLostAnswers: true }],
])(
	'loses nobody an edit on a service that %s',
	async (_name, options) => {
		updates = 0;
		const wrong: Record<number, string[]> = {};
		for (let seed = Number(LIVE_FIRST), n = 0; n < Number(LIVE_SEEDS); n++, seed++) {
			const problems = await run(seed, options);
			if (problems.length) wrong[seed] = problems;
		}
		expect(wrong).toEqual({});
		// Or the shows prove nothing.
		expect(updates > 0).toBe('hasShows' in options);
	},
	3_600_000,
);
