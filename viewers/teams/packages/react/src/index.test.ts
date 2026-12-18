import { act, createElement, createRef, useRef, useState, type RefObject } from 'react';
import { defineTeamsApp, type TeamsApp, type TeamsStateSource } from 'teams-viewer';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	useTeamsState,
	type TeamsHandle,
	type TeamsState,
} from './index';

(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const LOCAL = { mode: 'local' as const, iceServers: [] };
const tick = (ms = 0): Promise<void> => new Promise((r) => setTimeout(r, ms));

let root: Root | undefined;
afterEach(() => {
	act(() => root?.unmount());
	root = undefined;
	document.body.replaceChildren();
	localStorage.clear();
});

function render(node: ReturnType<typeof createElement>): HTMLDivElement {
	const container = document.createElement('div');
	document.body.append(container);
	root = createRoot(container);
	act(() => root!.render(node));
	return container;
}

describe('React <Teams>', () => {
	it('mounts <teams-app> in a classed host and exposes the handle on its ref', async () => {
		const ref = createRef<TeamsHandle>();
		const onReady = vi.fn();
		const container = render(
			createElement(Teams, {
				ref,
				className: 'workspace',
				workspaceId: 'react-handle',
				userName: 'Ada',
				config: LOCAL,
				onReady,
			}),
		);
		const host = container.firstElementChild as HTMLElement;
		expect(host.style.display).toBe('contents');
		expect(host.querySelector('teams-app')).toBe(ref.current!.element);
		expect(ref.current!.element.className).toBe('workspace');
		await act(async () => {
			await ref.current!.element.updateComplete;
		});
		expect(onReady).toHaveBeenCalledOnce();
		expect(ref.current!.client).not.toBeNull();
		expect(ref.current!.getState()?.user.name).toBe('Ada');
	});

	it('useTeamsState(ref) and the building blocks follow the mounted workspace', async () => {
		let seen: TeamsState | null = null;
		let handle: RefObject<TeamsHandle | null> | undefined;
		function App() {
			const ref = useRef<TeamsHandle>(null);
			handle = ref;
			seen = useTeamsState(ref);
			const blocks = useTeamsBuildingBlocks(ref);
			return createElement(
				'div',
				null,
				createElement(TeamsBlock, { blocks, kind: 'channels', className: 'channels' }),
				createElement(Teams, {
					ref,
					workspaceId: 'react-state',
					userName: 'Grace',
					config: LOCAL,
				}),
			);
		}
		const container = render(createElement(App));
		await act(async () => {
			await handle!.current!.element.updateComplete;
			await tick(80);
		});
		expect(seen).not.toBeNull();
		expect((seen as TeamsState | null)?.user.name).toBe('Grace');
		expect(container.querySelector('.channels office-ui-channel-list')).not.toBeNull();
		await act(async () => {
			handle!.current!.disconnect();
			await handle!.current!.element.updateComplete;
		});
		expect(seen).toBeNull();
	});

	it('useTeamsState(ref) and the building blocks follow a <Teams> that is mounted again', async () => {
		let state: TeamsState | null = null;
		let client: unknown;
		let teams!: RefObject<TeamsHandle | null>;
		function App({ show }: { show: boolean }) {
			teams = useRef<TeamsHandle>(null);
			state = useTeamsState(teams);
			client = useTeamsBuildingBlocks(teams).client;
			return show
				? createElement(Teams, {
						ref: teams,
						workspaceId: 'react-remount',
						userName: 'Ada',
						config: LOCAL,
					})
				: null;
		}
		const draw = async (show: boolean) => {
			act(() => root!.render(createElement(App, { show })));
			await act(async () => void (await teams.current?.element.updateComplete));
		};
		render(createElement(App, { show: true }));
		await draw(true);
		expect(state).not.toBeNull();
		await draw(false);
		expect([state, client]).toEqual([null, null]);
		await draw(true);
		expect((state as TeamsState | null)?.user.name).toBe('Ada');
		expect(client).toBe(teams.current!.client);
	});

	it('useTeamsState keeps one subscription across re-renders', () => {
		const unsubscribe = vi.fn();
		const source: TeamsStateSource = {
			getState: () => null,
			subscribe: vi.fn(() => unsubscribe),
		};
		let rerender: (() => void) | undefined;
		function App() {
			const [count, setCount] = useState(0);
			rerender = () => setCount((n) => n + 1);
			useTeamsState(source);
			return createElement('span', null, String(count));
		}
		render(createElement(App));
		act(() => rerender!());
		act(() => rerender!());
		expect(source.subscribe).toHaveBeenCalledOnce();
		expect(unsubscribe).not.toHaveBeenCalled();
	});

	it('useTeamsBuildingBlocks(ref) follows the handle once and returns its client', async () => {
		defineTeamsApp();
		const proto = customElements.get('teams-app')!.prototype as TeamsApp;
		const subscribeState = vi.spyOn(proto, 'subscribeState');
		let client: unknown = 'unset';
		let handle: RefObject<TeamsHandle | null> | undefined;
		function App() {
			const ref = useRef<TeamsHandle>(null);
			handle = ref;
			client = useTeamsBuildingBlocks(ref).client;
			return createElement(Teams, {
				ref,
				workspaceId: 'react-blocks',
				userName: 'Lin',
				config: LOCAL,
			});
		}
		render(createElement(App));
		await act(async () => {
			await handle!.current!.element.updateComplete;
			await tick(40);
		});
		expect(client).not.toBeNull();
		expect(client).toBe(handle!.current!.client);
		// One subscription for the binding's state store and one for the blocks: the blocks must
		// not stop and follow the handle again when the ref resolves on a later render.
		expect(subscribeState).toHaveBeenCalledTimes(2);
		subscribeState.mockRestore();
	});
});
