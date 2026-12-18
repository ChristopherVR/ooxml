import { act, createElement, createRef, useRef, type RefObject } from 'react';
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
});
