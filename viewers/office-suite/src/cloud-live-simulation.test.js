// Several people in one cloud file with the Office app's own parts: its sessions, its library, its
// Save and the live changes, for a few hundred seeds. `LIVE_SEEDS=5000 LIVE_FIRST=1` runs more of
// them, and `LIVE_LOG=1` prints what happened in a seed that fails.
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import test from 'node:test';
import { createStorageSession } from 'ooxml-core/embedding';
import { SuiteCloudStorage } from './cloud-files.js';
import { liveStorage } from './cloud-live.js';

/** What the sessions need of a page. */
const PAGE = {
	'./editors.js': 'export const mountEditor = undefined, previewRefusal = Error;',
	'./settings.js': 'export const displayLanguage = undefined, onSettings = undefined;',
	'./focus-place.js':
		'export const focusPlace = () => null, returnFocus = () => true; export const deepActive = () => null, holds = () => true;',
	'./session-lock.js':
		"export const lockInput = undefined, takeQueued = () => []; export const takeComposed = () => '';",
};
const isHere = (url) => url?.includes('/live-simulation.') || url?.includes('/live-document.');
registerHooks({
	resolve(specifier, context, next) {
		const stub = context.parentURL?.endsWith('/session.js') && PAGE[specifier];
		if (stub)
			return { url: `data:text/javascript,${encodeURIComponent(stub)}`, shortCircuit: true };
		const isSource = specifier.startsWith('.') && (isHere(context.parentURL) || isHere(specifier));
		return next(
			isSource && !/\.[cm]?[jt]s$/u.test(specifier) ? `${specifier}.ts` : specifier,
			context,
		);
	},
});
const { SuiteSessions } = await import('./session.js');
const { decode, simulate, SimulatedEditor, World } =
	await import('../../../src/ui/src/files/__fixtures__/live-simulation.ts');

const { LIVE_SEEDS = '120', LIVE_FIRST = '1', LIVE_LOG } = process.env;

/** The library of one browser profile, which its tabs share. */
class Library {
	constructor(world) {
		this.world = world;
		const { file, bytes } = world.opened;
		this.record = {
			id: '1',
			kind: 'xlsx',
			name: file.name,
			revision: 1,
			bytes,
			cloud: { file, baseline: bytes, pending: false },
		};
	}
	async get() {
		await this.world.wait(0, 20);
		return structuredClone(this.record);
	}
	async create() {}
	async commit([{ document, expected }]) {
		await this.world.wait(0, 40);
		if (this.world.isTroubled && this.world.options.hasFullDisk && this.world.chance(0.1))
			throw new Error('The disk is full.');
		if (this.record.revision !== expected) throw new Error('This file changed in another session.');
		this.record = structuredClone(document);
	}
}

/** `target` for one tab: once that is gone, nothing it does arrives and nothing answers it. */
const forTab = (target, tab) =>
	new Proxy(target, {
		get: (from, name) => {
			const value = from[name];
			if (typeof value !== 'function' || name === 'isConflict' || name === 'sameContent')
				return value;
			if (name === 'watch') return (...input) => value.apply(from, input);
			return async (...input) => {
				const alive = () => tab.isGone && new Promise(() => {});
				await alive();
				try {
					const result = await value.apply(from, input);
					if (name === 'commit') tab.committed(input[0][0].document);
					return result;
				} finally {
					await alive();
				}
			};
		},
	});

/** One tab of the app with the document open. */
class Tab {
	constructor(world, who, library) {
		Object.assign(this, { world, who, library });
		this.open();
	}
	open() {
		const { world, who } = this;
		const doc = structuredClone(this.library.record);
		const tab = (this.tab = {
			isGone: false,
			committed: ({ bytes }) =>
				world.kept.push({ at: world.clock.now, who, values: decode(bytes) }),
		});
		const library = forTab(this.library, tab);
		const sessions = Object.assign(Object.create(SuiteSessions.prototype), {
			store: library,
			sessions: new Map(),
			update() {},
			lock: () => {
				const { editor } = this;
				editor.isHeld = true;
				this.locks += 1;
				return () => (editor.isHeld = (this.locks -= 1) > 0);
			},
			settleComposed() {},
		});
		this.locks = 0;
		const session = {
			doc,
			node: { setAttribute() {} },
			version: 0,
			saved: 0,
			loading: false,
			pending: Promise.resolve(),
		};
		session.ready = Promise.resolve(session);
		sessions.sessions.set('1', session);
		const cloud = new SuiteCloudStorage({
			store: library,
			client: forTab(world.provider(who), tab),
			createSession: createStorageSession,
			merge: world.merge,
			live: true,
			keyOf: (file) => file.itemId,
			serializeFile: (file) => ({ ...file }),
			adopted: (next) => sessions.reload(next),
			conflict: async ({ conflict }) => {
				await world.wait(500, 3_000);
				if (world.chance(0.15)) return 'cancel';
				if (world.chance(0.1)) {
					const [mine, theirs] = [decode(conflict.local), decode(conflict.remote.bytes)];
					world.note(
						`${who} opens the latest version ${JSON.stringify([mine, theirs, this.editor.content])}`,
					);
					for (const [key, value] of Object.entries({ ...mine, ...this.editor.content }))
						if (theirs[key] !== value)
							world.decided.add(`${key}=${value}`).add(`${key}=${mine[key]}`);
					return 'latest';
				}
				return { choices: world.decide(conflict) };
			},
		});
		sessions.remote = cloud;
		const storage = liveStorage(cloud, sessions, session);
		let clean = 0;
		this.editor = new SimulatedEditor(world, who, decode(doc.bytes), {
			live: storage.live,
			save: (bytes) => storage.saveLive(bytes, { reason: 'save', isAutomatic: true }),
			status: storage.liveStatus,
			edited: () => (session.version += 1),
		});
		const { editor } = this;
		session.editor = {
			save: async () => {
				clean = editor.revision;
				const bytes = world.encode(editor.content);
				await world.wait(0, 60);
				return bytes;
			},
			load: (bytes) => editor.load(decode(bytes)),
			clean: () => editor.revision === clean && editor.markClean(),
		};
		Object.assign(this, { sessions, session });
	}
	async save() {
		if (this.editor.isInUse || this.tab.isGone) return;
		this.world.note(`${this.who} chooses Save`);
		await this.sessions
			.save('1')
			.catch((error) => this.world.note(`${this.who}: ${error.message}`));
	}
	async crash() {
		const { world, who, library, editor } = this;
		if (!world.options.hasCrashes || this.tab.isGone) return;
		const kept = decode(library.record.bytes);
		world.crashed(who, editor.content);
		world.note(`${who} crashes; the library has ${JSON.stringify(kept)}`);
		editor.document.stop();
		editor.isInUse = editor.isHeld = true;
		this.sessions.sessions.clear();
		this.tab.isGone = true;
		// What it was writing is written or not before anybody reads the library again.
		await world.wait(60, 200);
		this.open();
	}
	isUnsaved() {
		return this.sessions.isDirty('1');
	}
	problems() {
		const { who, world, library } = this;
		const { bytes, cloud } = library.record;
		const [mine, baseline] = [bytes, cloud.baseline].map(decode);
		const wrong = [];
		// A library that could not be written is behind, but then it says so of all its parts.
		if (cloud.pending) wrong.push(`the library of ${who} waits`);
		const isStale = world.options.hasFullDisk && cloud.file.eTag !== world.opened.file.eTag;
		if ((!isStale && !world.wasFile(mine)) || JSON.stringify(mine) !== JSON.stringify(baseline))
			wrong.push(`the library of ${who} has ${JSON.stringify([mine, baseline])}`);
		if (!world.options.hasFullDisk && JSON.stringify(mine) !== JSON.stringify(world.stored))
			wrong.push(`the library of ${who} is behind`);
		if (this.isUnsaved()) wrong.push(`the tab of ${who} is unsaved`);
		return wrong;
	}
}

async function run(seed, options) {
	const world = new World(seed, options);
	world.clock.install();
	try {
		const shared = options.hasTabs && new Library(world);
		const people = ['u', 'v', 'w']
			.slice(0, world.between(2, 3))
			.map((who, index) => new Tab(world, who, (index < 2 && shared) || new Library(world)));
		const wrong = await simulate(world, people);
		if (wrong.length && LIVE_LOG) console.log(world.log.join('\n'));
		return wrong;
	} finally {
		world.clock.restore();
	}
}

/** Its code loads once, in real time. */
async function preload() {
	const world = new World(0);
	world.isTroubled = false;
	const session = createStorageSession(world.provider('x'), world.opened, { live: true });
	await session.storage.live.pull(undefined);
}

for (const [name, options] of Object.entries({
	'a slow service and a full disk': { hasFullDisk: true },
	'lost answers': { hasLostAnswers: true },
	'tabs that crash': { hasCrashes: true, hasFullDisk: true },
	'two tabs of one library': { hasTabs: true, hasFullDisk: true },
	'everything at once': {
		hasLostAnswers: true,
		hasCrashes: true,
		hasTabs: true,
		hasFullDisk: true,
	},
}))
	test(`nobody loses an edit with ${name}`, async () => {
		await preload();
		const wrong = {};
		for (let seed = Number(LIVE_FIRST), n = 0; n < Number(LIVE_SEEDS); n++, seed++) {
			const problems = await run(seed, options);
			if (problems.length) wrong[seed] = problems;
		}
		assert.deepEqual(wrong, {});
	});
