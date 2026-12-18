import { createTeamsClient, type TeamsClient } from '../teams/store';
import { createLiveTeamsHost } from './live-teams';

const tick = () => new Promise((resolve) => setTimeout(resolve, 0));
const clients: TeamsClient[] = [];
afterEach(() => {
	for (const client of clients.splice(0)) client.destroy();
});
async function workspace(id: string) {
	const client = createTeamsClient({ workspaceId: id, user: { id: 'ada', name: 'Ada' } });
	clients.push(client);
	client.createChannel('Project');
	await tick();
	await client.send({ text: 'Kick-off at nine' });
	return { client, channelId: client.getState().selectedChannelId };
}
const texts = (client: TeamsClient, id: string) =>
	client.workspace.chat.messages(id).map((message) => message.text);

test('lists and reads conversations by id; nothing without a target', async () => {
	const { client, channelId } = await workspace('assistant-read');
	const host = createLiveTeamsHost({ review: () => true });
	expect(host.describe()).toEqual([]);
	host.register('team', () => client);
	expect(host.targets()).toEqual([{ id: 'team', format: 'teams', readOnly: false }]);
	expect((await host.call('teams_list_channels', { target: 'team' })).result).toContainEqual(
		expect.objectContaining({ id: channelId, name: 'Project' }),
	);
	const read = await host.call('teams_read_messages', { target: 'team', params: { channelId } });
	expect(read).toMatchObject({
		changed: false,
		result: [{ author: 'Ada', text: 'Kick-off at nine' }],
	});
	await expect(host.call('teams_list_channels', {} as never)).rejects.toThrow('needs a target');
	await expect(
		host.call('teams_read_messages', { target: 'team', params: { channelId: 'secret' } }),
	).rejects.toThrow('no channel');
	await expect(host.call('constructor', { target: 'team' })).rejects.toThrow('Unknown tool');
});

test('a draft is posted only when the person sends it', async () => {
	const { client, channelId } = await workspace('assistant-draft');
	let answer: unknown = false;
	const host = createLiveTeamsHost({ review: async () => answer as boolean });
	const stop = host.register('team', () => client);
	const draft = () =>
		host.call('teams_draft_message', { target: 'team', params: { channelId, text: 'Done' } });
	expect(await draft()).toMatchObject({ changed: false, result: { discarded: true } });
	answer = 'yes';
	expect((await draft()).changed).toBe(false);
	expect(texts(client, channelId)).toEqual(['Kick-off at nine']);
	answer = true;
	expect(await draft()).toMatchObject({ changed: true, result: { channelName: 'Project' } });
	expect(texts(client, channelId)).toEqual(['Kick-off at nine', 'Done']);
	stop();
	await expect(draft()).rejects.toThrow('No open workspace');
});

test('a client replaced during the review, or drafting turned off, posts nothing', async () => {
	const { client, channelId } = await workspace('assistant-gone');
	let current: TeamsClient | null = client;
	let allowed = true;
	const host = createLiveTeamsHost({
		allowDrafts: () => allowed,
		review: () => {
			current = null;
			return true;
		},
	});
	host.register('team', () => current);
	const draft = () =>
		host.call('teams_draft_message', { target: 'team', params: { channelId, text: 'Late' } });
	await expect(draft()).rejects.toThrow('not connected');
	current = client;
	allowed = false;
	await expect(draft()).rejects.toThrow('turned off');
	expect(host.describe().map((tool) => tool.name)).not.toContain('teams_draft_message');
	expect(texts(client, channelId)).toEqual(['Kick-off at nine']);
});
