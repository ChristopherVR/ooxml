import { createTeamsClient, type TeamsClient } from './store';

const tick = (ms = 0): Promise<void> => new Promise((r) => setTimeout(r, ms));
const clients: TeamsClient[] = [];
const make = (name: string, workspaceId: string, extra = {}): TeamsClient => {
	const c = createTeamsClient({ workspaceId, user: { id: name, name }, ...extra });
	clients.push(c);
	return c;
};
afterEach(() => {
	for (const c of clients.splice(0)) c.destroy();
});

describe('mentions through the client', () => {
	it('offers channel members and groups, then stores and syncs mentions', async () => {
		const ada = make('ada', 'mention-client');
		const bob = make('bob', 'mention-client');
		ada.createChannel('Ops');
		await tick(150);
		await bob.send({ text: 'hello from bob' });
		await tick(150);
		expect(ada.getState().mentionTargets.map((t) => t.name)).toEqual(['bob', 'channel', 'team']);
		await ada.send({ text: 'ping @bob and @channel' });
		await tick(150);
		const message = bob.getState().messages.at(-1)!;
		expect(message.mentions?.map((m) => [m.kind, m.id])).toEqual([
			['user', 'bob'],
			['channel', 'channel'],
		]);
	});

	it('keeps mentions when a message is edited', async () => {
		const ada = make('ada', 'mention-edit');
		const bob = make('bob', 'mention-edit');
		ada.createChannel('Ops');
		await tick(150);
		await bob.send({ text: 'hi' });
		await tick(150);
		await ada.send({ text: 'ping @bob' });
		await tick(100);
		ada.startEdit(ada.getState().messages.at(-1)!.id);
		await tick(50);
		await ada.send({ text: 'ping @bob, please look' });
		await tick(100);
		const edited = ada.getState().messages.at(-1)!;
		expect(edited.text).toBe('ping @bob, please look');
		expect(edited.mentions).toHaveLength(1);
		expect(edited.editedAt).toBeGreaterThan(0);
	});

	it('stores picked names with the @ and shows them without it while editing', async () => {
		const ada = make('ada', 'mention-plain');
		const bob = make('bob', 'mention-plain');
		ada.createChannel('Ops');
		await tick(150);
		await bob.send({ text: 'hi' });
		await tick(150);
		await ada.send({
			text: 'hello bob, the channel is quiet',
			mentions: [{ kind: 'user', id: 'bob', name: 'bob' }],
		});
		await tick(100);
		const message = ada.getState().messages.at(-1)!;
		expect(message.text).toBe('hello @bob, the channel is quiet');
		expect(message.mentions).toHaveLength(1);
		ada.startEdit(message.id);
		await tick(50);
		expect(ada.getState().draft.text).toBe('hello bob, the channel is quiet');
		await ada.send({ text: 'hello bob, all quiet' });
		await tick(100);
		expect(ada.getState().messages.at(-1)!.text).toBe('hello @bob, all quiet');
	});
});

it('retains the original spans after sending and reopening a Unicode message', async () => {
	const workspace = 'mention-unicode-roundtrip';
	const data = new Map<string, string>();
	const storage = {
		getItem: (key: string) => data.get(key) ?? null,
		setItem: (key: string, value: string) => data.set(key, value),
	};
	const writer = make('writer', workspace, { storage });
	writer.createChannel('Review');
	await tick();
	await writer.send({
		text: '\u0130stanbul, ask Ada and \u0130pek',
		mentions: [
			{ kind: 'user', id: 'ada', name: 'Ada' },
			{ kind: 'user', id: 'ipek', name: '\u0130pek' },
		],
	});
	writer.flushStorage();
	writer.destroy();
	clients.splice(clients.indexOf(writer), 1);
	const reader = make('writer', workspace, { storage });
	reader.select(reader.getState().channels.find((channel) => channel.name === 'Review')!.id);
	await tick();
	const message = reader.getState().messages.at(-1)!;
	expect(message.text).toBe('\u0130stanbul, ask @Ada and @\u0130pek');
	expect(
		message.mentions?.map(({ id, start, end }) => [id, message.text.slice(start, end)]),
	).toEqual([
		['ada', '@Ada'],
		['ipek', '@\u0130pek'],
	]);
	reader.startEdit(message.id);
	await tick(50);
	expect(reader.getState().draft.text).toBe('\u0130stanbul, ask Ada and \u0130pek');
});
