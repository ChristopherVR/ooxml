import { createApp, defineComponent, h, nextTick, ref, type App } from 'vue';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	useTeamsState,
	type TeamsHandle,
} from './index';

const LOCAL = { mode: 'local' as const, iceServers: [] };
const tick = (ms = 0): Promise<void> => new Promise((r) => setTimeout(r, ms));

let app: App | undefined;
afterEach(() => {
	app?.unmount();
	app = undefined;
	document.body.replaceChildren();
	localStorage.clear();
});

function mount(component: ReturnType<typeof defineComponent>): HTMLDivElement {
	const container = document.createElement('div');
	document.body.append(container);
	app = createApp(component);
	app.mount(container);
	return container;
}

describe('Vue <Teams>', () => {
	it('exposes the handle on the template ref, emits events and follows state', async () => {
		const teams = ref<TeamsHandle>();
		const onReady = vi.fn();
		const onClientChange = vi.fn();
		let state: ReturnType<typeof useTeamsState> | undefined;
		let blocks: ReturnType<typeof useTeamsBuildingBlocks> | undefined;
		const container = mount(
			defineComponent({
				setup() {
					state = useTeamsState(teams);
					blocks = useTeamsBuildingBlocks(teams);
					return () =>
						h('div', [
							h(TeamsBlock, { blocks: blocks!, kind: 'channels', class: 'channels' }),
							h(Teams, {
								ref: teams,
								class: 'workspace',
								workspaceId: 'vue-handle',
								userName: 'Ada',
								config: LOCAL,
								onReady,
								onClientChange,
							}),
						]);
				},
			}),
		);
		await nextTick();
		const handle = teams.value!;
		await handle.element.updateComplete;
		await tick(80);
		expect(container.querySelector('.workspace teams-app')).toBe(handle.element);
		expect(handle.element.classList.contains('workspace')).toBe(true);
		expect(onReady).toHaveBeenCalledOnce();
		expect(onClientChange).toHaveBeenCalledWith({ client: handle.client });
		expect(state!.value?.user.name).toBe('Ada');
		expect(container.querySelector('.channels office-ui-channel-list')).not.toBeNull();
		handle.disconnect();
		await handle.element.updateComplete;
		expect(state!.value).toBeNull();
		expect(handle.client).toBeNull();
	});
});
