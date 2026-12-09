import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { setImmediate } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/teams/index.mjs', ROOT);
const SEARCH_LIMIT = 50;
const WORKSPACE = 'benchmark-search';
const AUTHORS = [
	{ id: 'ada', name: 'Ada Reyes' },
	{ id: 'lin', name: 'Lin Zhao' },
	{ id: 'max', name: 'Max Schmidt' },
	{ id: 'jordan', name: 'Jordan Lee' },
];
export const SEARCH_QUERIES = {
	broad: '  DEPLOYMENT  ',
	narrow: 'deployment amber',
	author: 'jordan lee',
	miss: 'no matching issue',
	clear: '',
};
const sha256 = (input) => createHash('sha256').update(input).digest('hex');
const topics = [
	'Morning coordination',
	'Field support',
	'Operations',
	'Quality review',
	'Planning',
	'Customer onboarding',
	'Documentation',
	'Release readiness',
	'Inventory',
	'Payments',
	'Engineering',
	'Archived delivery',
];
const updates = [
	'Awaiting confirmation from the support team.',
	'Reviewed the checklist and shared the notes.',
	'The customer walkthrough is scheduled for tomorrow.',
	'Please verify the workbook before closing the ticket.',
];

// Use the app's local storage and no peer, network, or browser clock.
class EmptyBroadcastChannel {
	onmessage = null;
	close() {}
	postMessage(_message) {}
}

function openClient(createTeamsClient, data, workspaceId = WORKSPACE) {
	return createTeamsClient({
		workspaceId,
		user: { id: 'benchmark-reader', name: 'Benchmark Reader' },
		BroadcastChannel: EmptyBroadcastChannel,
		storage: {
			getItem: (key) => data.get(key) ?? null,
			setItem: (key, value) => data.set(key, value),
		},
		idleMinutes: 0,
		reminderCheckMs: 0,
	});
}

export function searchWorkload(rows) {
	const messages = [];
	// Interleave channels to exercise global ordering, not just sorting within one channel.
	for (let row = 0; row < rows; row++)
		for (const [channel, name] of topics.entries()) {
			const issue = row * topics.length + channel;
			const tag = issue % 173 === 0 ? 'amber' : issue % 3 === 0 ? 'routine' : null;
			const archived = channel === topics.length - 1;
			const deleted = row === rows - 1 && channel === 0;
			const author = AUTHORS[(row + channel) % AUTHORS.length];
			const subject = tag ? `Deployment ${tag}` : 'Delivery check';
			messages.push({
				channelId: `bench-${channel}`,
				channelName: name,
				author,
				text: `${subject} for ticket ${6000 + issue}. ${updates[(row + channel) % updates.length]}`,
				tag,
				archived,
				deleted,
			});
		}
	return messages;
}

function projection({ channelId, channelName, author, text }) {
	return [channelId, channelName, author.id, author.name, text];
}

export function expectedSearchResults(messages) {
	const visible = messages.filter(({ archived, deleted }) => !archived && !deleted).reverse();
	const results = (matches) => visible.filter(matches).slice(0, SEARCH_LIMIT).map(projection);
	return {
		broad: results(({ tag }) => tag !== null),
		narrow: results(({ tag }) => tag === 'amber'),
		author: results(({ author }) => author.id === 'jordan'),
		miss: [],
		clear: [],
	};
}

export function verifySearchResults(state, query, expected) {
	assert.equal(state.searchQuery, query, 'Search state was not updated');
	const actual = state.searchResults.map(({ channelId, channelName, message }) =>
		projection({
			channelId,
			channelName,
			author: { id: message.authorId, name: message.authorName },
			text: message.text,
		}),
	);
	assert.deepEqual(actual, expected, `Search output differed for query ${JSON.stringify(query)}`);
	return { results: actual.length, sha256: sha256(JSON.stringify(actual)) };
}

async function seed({ createTeamsClient, createChatStore }, workspaceId, messages) {
	const data = new Map();
	const client = openClient(createTeamsClient, data, workspaceId);
	const { session, chat } = client.workspace;
	const stores = new Map(
		AUTHORS.map((author) => [author.id, createChatStore(session.doc, author)]),
	);
	try {
		session.doc.transact(() => {
			for (const [index, name] of topics.entries()) {
				const id = `bench-${index}`;
				assert.ok(chat.createChannel({ id, name }), `could not create ${id}`);
				if (index === topics.length - 1) chat.archiveChannel(id);
			}
			for (const { channelId, author, text, deleted } of messages) {
				const store = stores.get(author.id);
				const message = store.post(channelId, { text });
				assert.ok(message, 'fixture post was rejected');
				if (deleted) assert.ok(store.remove(channelId, message.id), 'fixture delete was rejected');
			}
		});
		// The client finalizes first-sync setup on a later turn; let it persist its normal schema.
		await setImmediate();
		client.select(messages[0].channelId);
		client.flushStorage();
	} finally {
		for (const store of stores.values()) store.destroy();
		client.destroy();
	}
	return data;
}

function search(client, query) {
	return new Promise((resolve, reject) => {
		const finish = () => {
			const state = client.getState();
			if (state.searchQuery !== query) return;
			clearTimeout(timeout);
			unsubscribe();
			resolve(state);
		};
		const unsubscribe = client.subscribe(finish);
		const timeout = setTimeout(() => {
			unsubscribe();
			reject(new Error(`No Teams state published for query ${JSON.stringify(query)}`));
		}, 10_000);
		client.search(query);
	});
}

export async function createTeamsSearchFixture(engine, rows, workspaceId = WORKSPACE) {
	const messages = searchWorkload(rows);
	return {
		data: await seed(engine, workspaceId, messages),
		initial: {
			channelName: messages[0].channelName,
			message: messages.findLast(({ channelId, deleted }) => channelId === 'bench-0' && !deleted)
				?.text,
		},
		expected: expectedSearchResults(messages),
		info: {
			channels: topics.length,
			archivedChannels: 1,
			messages: messages.length,
			deletedMessages: messages.filter(({ deleted }) => deleted).length,
			authors: AUTHORS.length,
			semanticSha256: sha256(JSON.stringify(messages)),
		},
	};
}

export async function benchmarkTeamsSearch(engine, { rows, runs }) {
	const { data, expected, info } = await createTeamsSearchFixture(engine, rows);
	const outputs = {};
	const measurements = Object.fromEntries(
		['restore', ...Object.keys(SEARCH_QUERIES)].map((k) => [k, []]),
	);
	for (let run = 0; run <= runs; run++) {
		const measure = (name, operation) =>
			time(operation, run === 0 ? undefined : measurements[name]);
		const storage = new Map(data);
		const client = await measure('restore', () => openClient(engine.createTeamsClient, storage));
		try {
			assert.equal(
				client.getState().channels.filter(({ id }) => id.startsWith('bench-')).length,
				topics.length - 1,
				'the public channel history was not restored',
			);
			for (const [name, query] of Object.entries(SEARCH_QUERIES)) {
				const state = await measure(name, () => search(client, query));
				outputs[name] = verifySearchResults(state, query, expected[name]);
			}
			for (const [index, name] of topics.entries()) {
				assert.equal(
					client.workspace.chat.messages(`bench-${index}`).length,
					rows,
					`the history of ${name} was not fully restored`,
				);
			}
		} finally {
			client.destroy();
		}
	}
	return {
		runs,
		warmups: 1,
		fixture: info,
		outputs,
		timing: summarizeTimings(measurements),
	};
}

function count(value, maximum, option) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > maximum)
		throw new RangeError(`${option} must be an integer between 1 and ${maximum}`);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			rows: { type: 'string', default: '600' },
			runs: { type: 'string', default: '5' },
		},
	});
	const rows = count(values.rows, 950, '--rows');
	const runs = count(values.runs, 50, '--runs');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const result = await benchmarkTeamsSearch(await import(ENTRY.href), { rows, runs });
	console.log(
		JSON.stringify(
			{
				benchmark: 'teams-search-v1',
				revision,
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
