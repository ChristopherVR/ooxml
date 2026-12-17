import { afterEach, describe, expect, it, vi } from 'vitest';
import { createStateStore, deferredHandle, handleKeys, optionNames } from '../../bindings/index';
import { mountTeamsElement, TEAMS_CONTRACT } from './bind';
import {
	TEAMS_HANDLE,
	TEAMS_HANDLE_OPTIONS,
	teamsStateSource,
	teamsStateStore,
	type TeamsHandle,
} from './handle';
import { createTeamsBlocks } from './blocks';
import { lifecycleListener } from './lifecycle';
import type { TeamsClient, TeamsState } from 'ooxml-core/teams';
import { createTeams } from './store';

const LOCAL = { mode: 'local' as const, iceServers: [] };
const tick = (ms = 0): Promise<void> => new Promise((r) => setTimeout(r, ms));

afterEach(() => {
	document.body.replaceChildren();
	localStorage.clear();
});

function host(): HTMLDivElement {
	const div = document.createElement('div');
	document.body.append(div);
	return div;
}

describe('the Teams handle', () => {
	it('lists every member in the contract', () => {
		expect(TEAMS_CONTRACT.handle).toBe(TEAMS_HANDLE);
		expect(handleKeys(TEAMS_HANDLE).sort()).toEqual(
			[
				'client',
				'connect',
				'disconnect',
				'element',
				'focus',
				'getState',
				'leaveCall',
				'previewContent',
				'selectChannel',
				'send',
				'startCall',
				'subscribe',
			].sort(),
		);
	});

	it('behaves predictably before mount', async () => {
		const handle = deferredHandle<TeamsHandle>(TEAMS_HANDLE, () => null, TEAMS_HANDLE_OPTIONS);
		expect(handle.client).toBeNull();
		expect(handle.getState()).toBeUndefined();
		expect(() => handle.element).toThrow('Teams is not mounted');
		expect(() => handle.subscribe(() => undefined)).toThrow('Teams is not mounted');
		await expect(handle.send({ text: 'hi' })).rejects.toThrow('Teams is not mounted');
		expect(() => handle.disconnect()).not.toThrow();
		expect(() => handle.focus()).not.toThrow();
	});

	it('follows the mounted element: state, restarts, disconnect and lifecycle events', async () => {
		const onClientChange = vi.fn();
		const onStatusChange = vi.fn();
		const onReady = vi.fn();
		const mounted = mountTeamsElement(host(), {
			workspaceId: 'handle-a',
			userName: 'Ada',
			userId: 'ada',
			config: LOCAL,
			className: 'workspace',
			onClientChange,
			onStatusChange,
			onReady,
		});
		await mounted.element.updateComplete;
		expect(mounted.element.className).toBe('workspace');
		expect(onReady).toHaveBeenCalledOnce();
		expect(mounted.client).not.toBeNull();
		expect(onClientChange).toHaveBeenLastCalledWith({ client: mounted.client });
		expect(mounted.getState()?.user.name).toBe('Ada');
		const seen = vi.fn();
		const stop = mounted.subscribe(seen);
		const first = mounted.client;
		mounted.update({
			workspaceId: 'handle-b',
			userName: 'Ada',
			userId: 'ada',
			config: LOCAL,
			onClientChange,
			onStatusChange,
		});
		await mounted.element.updateComplete;
		expect(onClientChange).toHaveBeenLastCalledWith({ client: mounted.client });
		expect(mounted.client).not.toBe(first);
		expect(seen).toHaveBeenCalled();
		mounted.client!.createChannel('Ops');
		await tick(10);
		expect(mounted.getState()?.channels.some((c) => c.name === 'Ops')).toBe(true);
		expect(mounted.selectChannel(mounted.getState()!.channels[0]!.id)).toBe(true);
		mounted.disconnect();
		await mounted.element.updateComplete;
		expect(mounted.client).toBeNull();
		expect(mounted.getState()).toBeNull();
		expect(onClientChange).toHaveBeenLastCalledWith({ client: null });
		mounted.connect();
		await mounted.element.updateComplete;
		expect(mounted.client).not.toBeNull();
		await mounted.send({ text: 'hello' });
		await tick(10);
		expect(mounted.getState()?.messages.some((m) => m.text === 'hello')).toBe(true);
		expect(onStatusChange).toHaveBeenCalled();
		stop();
		mounted.destroy();
		expect(mounted.element.isConnected).toBe(false);
	});

	it('turns client and status changes into lifecycle events, with teams-error on failure', () => {
		const emit = vi.fn();
		const client = {} as TeamsClient;
		let now: { client: TeamsClient | null; state: TeamsState | null } = {
			client: null,
			state: null,
		};
		const listener = lifecycleListener(() => now, emit);
		now = { client, state: { status: 'connecting', mode: 'server' } as TeamsState };
		listener();
		expect(emit.mock.calls.map((c) => c[0])).toEqual([
			'teams-client-change',
			'teams-status-change',
		]);
		listener();
		expect(emit).toHaveBeenCalledTimes(2);
		now = { client, state: { status: 'error', mode: 'server' } as TeamsState };
		listener();
		expect(emit).toHaveBeenLastCalledWith('teams-error', {
			kind: 'connection',
			error: expect.any(Error),
		});
		now = { client: null, state: null };
		listener();
		expect(emit).toHaveBeenCalledWith('teams-client-change', { client: null });
		expect(emit).toHaveBeenLastCalledWith('teams-status-change', {
			status: 'disconnected',
			mode: null,
		});
	});

	it('declares state and lifecycle for the kit without firing a callback twice', async () => {
		expect(optionNames(TEAMS_CONTRACT).filter((o) => o === 'onError' || o === 'onReady')).toEqual([
			'onReady',
			'onError',
		]);
		const onError = vi.fn();
		const mounted = mountTeamsElement(host(), { workspaceId: 'handle-once', onError });
		const detail = { kind: 'connection', error: new Error('x') };
		mounted.element.dispatchEvent(new CustomEvent('teams-error', { detail }));
		expect(onError).toHaveBeenCalledOnce();
		expect(onError).toHaveBeenCalledWith(detail);
		const store = createStateStore(TEAMS_CONTRACT.state!);
		store.attach(mounted.element);
		mounted.update({ workspaceId: 'handle-once', userName: 'Ada', config: LOCAL });
		await mounted.element.updateComplete;
		expect(store.getSnapshot()?.user.name).toBe('Ada');
		expect(teamsStateStore(mounted).getSnapshot()?.user.name).toBe('Ada');
		store.detach();
		mounted.destroy();
	});

	it('reads the element itself as a state source', async () => {
		const mounted = mountTeamsElement(host(), {
			workspaceId: 'handle-source',
			userName: 'Ada',
			config: LOCAL,
		});
		await mounted.element.updateComplete;
		const source = teamsStateSource(mounted.element);
		expect(source.getState()?.user.name).toBe('Ada');
		mounted.destroy();
	});
});

describe('building blocks', () => {
	it('render the app elements over a client and act on it', async () => {
		const client = createTeams({
			workspaceId: `blocks-${Date.now()}`,
			user: { id: 'ada', name: 'Ada' },
			config: LOCAL,
		});
		client.createChannel('Ops');
		await tick(10);
		const blocks = createTeamsBlocks(client);
		const channels = host();
		const composer = host();
		const messages = host();
		blocks.ref('channels')(channels);
		blocks.mount('composer', composer);
		const release = blocks.mount('messages', messages);
		const list = channels.querySelector('office-ui-channel-list')!;
		expect(list).not.toBeNull();
		const ops = client.getState().channels.find((c) => c.name === 'Ops')!;
		list.dispatchEvent(new CustomEvent('office-channel-select', { detail: { id: ops.id } }));
		expect(client.getState().selectedChannelId).toBe(ops.id);
		composer
			.querySelector('office-ui-chat-composer')!
			.dispatchEvent(new CustomEvent('office-chat-send', { detail: { text: 'from a block' } }));
		await tick(10);
		expect(client.getState().messages.some((m) => m.text === 'from a block')).toBe(true);
		expect(messages.querySelector('office-ui-chat-list')).not.toBeNull();
		release();
		expect(messages.childElementCount).toBe(0);
		blocks.ref('channels')(null);
		expect(channels.childElementCount).toBe(0);
		blocks.destroy();
		client.destroy();
	});

	it('follow a mounted handle, including one handed in before it mounted', async () => {
		let mounted: ReturnType<typeof mountTeamsElement> | null = null;
		const handle = deferredHandle<TeamsHandle>(TEAMS_HANDLE, () => mounted, TEAMS_HANDLE_OPTIONS);
		const blocks = createTeamsBlocks(handle);
		const channels = host();
		blocks.ref('channels')(channels);
		expect(channels.childElementCount).toBe(0);
		mounted = mountTeamsElement(host(), {
			workspaceId: 'blocks-handle',
			userName: 'Ada',
			config: LOCAL,
		});
		await mounted.element.updateComplete;
		await tick(60);
		expect(channels.querySelector('office-ui-channel-list')).not.toBeNull();
		mounted.disconnect();
		await mounted.element.updateComplete;
		expect(channels.querySelector('office-ui-channel-list')).toBeNull();
		blocks.destroy();
		mounted.destroy();
	});
});
