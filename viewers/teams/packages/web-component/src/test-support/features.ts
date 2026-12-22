// The presence, defaults and assistant behaviour every binding must show, over the real
// `<teams-app>`. Each framework's `features.test.ts` supplies a small page in its own idiom.
import type {
	AssistantCommands,
	AssistantState,
	EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import type { TeamsCollaborationState } from 'ooxml-ui/bindings/collaboration';
import type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
import { normalizeAiPolicy } from 'ooxml-core/ai';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import type { TeamsApp, TeamsClient, TeamsProps } from '../index';

/** Waits long enough for the code an editor loads on first use, on a busy computer too. */
const waitFor = <T>(check: () => T | Promise<T>) => vi.waitFor(check, { timeout: 10_000 });

export interface PageState {
	/** Whether the workspace is on the page; the hooks stay. */
	show: boolean;
	props: Pick<TeamsProps, 'workspaceId' | 'userName' | 'userId' | 'config' | 'theme' | 'locale'>;
	/** The provider's value; `null` at mount means no provider at all. */
	defaults: OfficeDefaults | null;
	assistant: EditorAssistantOptions;
}

export interface FeaturePage {
	set(patch: Partial<PageState>): void;
	presence(): TeamsCollaborationState;
	assistant(): AssistantCommands & { readonly state: AssistantState };
	unmount(): void;
}
export type MountPage = (host: HTMLElement, state: PageState) => FeaturePage | Promise<FeaturePage>;

let rooms = 0;

export function describeTeamsFeatures(framework: string, mountPage: MountPage): void {
	let page: FeaturePage | undefined;
	// The document tools load with the first call. They are large, and on a busy computer that can take
	// longer than a test may wait for an edit to be proposed.
	beforeAll(() => import('ooxml-core/automation'), 120_000);
	afterEach(() => {
		page?.unmount();
		page = undefined;
		document.body.replaceChildren();
		localStorage.clear();
	});

	async function open(patch: Partial<PageState> = {}) {
		const host = document.body.appendChild(document.createElement('div'));
		const props: PageState['props'] = {
			workspaceId: `${framework.toLowerCase()}-features-${++rooms}`,
			userName: 'Ada',
			userId: 'ada',
			config: { mode: 'local', iceServers: [] },
			...patch.props,
		};
		const element = () => host.querySelector('teams-app') as TeamsApp | null;
		page = await mountPage(host, { show: true, defaults: null, assistant: {}, ...patch, props });
		await waitFor(() => expect(page!.presence().active).toBe(true));
		return { page, props, element };
	}
	const addChannel = (client: TeamsClient) => {
		client.createChannel('Ops');
		return waitFor(() => {
			const found = client.getState().channels.find(({ name }) => name === 'Ops');
			expect(found).toBeDefined();
			return found!;
		});
	};
	const shown = (el: TeamsApp | null) => [el?.getAttribute('data-office-theme'), el?.locale];
	const themeKey = (props: PageState['props']) => `teams:theme:${props.workspaceId}:ada`;

	describe(`${framework} features`, () => {
		it('presence follows the workspace through disconnect, unmount and remount', async () => {
			const { page, element } = await open();
			const presence = page.presence();
			expect(presence).toMatchObject({ mode: 'local', readOnly: false, peers: [] });
			expect(presence.people).toEqual([expect.objectContaining({ name: 'Ada', self: true })]);
			expect(page.presence()).toBe(presence);
			element()!.disconnect();
			await waitFor(() => expect(page.presence()).toMatchObject({ status: 'off', people: [] }));
			element()!.connect();
			await waitFor(() => expect(page.presence().active).toBe(true));
			const first = element()!;
			page.set({ show: false });
			await waitFor(() => expect(page.presence()).toMatchObject({ active: false }));
			expect(element()).toBeNull();
			page.set({ show: true });
			await waitFor(() => expect(page.presence().active).toBe(true));
			expect(element()).not.toBe(first);
			expect(element()!.workspaceId).toBe(first.workspaceId);
		});

		it('takes locale and theme from the provider, live, and an explicit prop wins', async () => {
			const { page, props, element } = await open({
				defaults: { theme: 'dark', locale: 'de', themeColors: { primary: 'red' } },
			});
			const el = element()!;
			const { client } = el;
			expect(shown(el)).toEqual(['dark', 'de']);
			page.set({ defaults: { theme: 'light', locale: 'fr' } });
			await waitFor(() => expect(shown(el)).toEqual(['light', 'fr']));
			page.set({ props: { ...props, theme: 'dark', locale: 'es' } });
			await waitFor(() => expect(shown(el)).toEqual(['dark', 'es']));
			page.set({ props, defaults: { theme: 'auto' } });
			await waitFor(() => expect(shown(el)).toEqual([null, '']));
			// A provider without a theme leaves the theme the person saved in charge.
			localStorage.setItem(themeKey(props), 'dark');
			page.set({ defaults: { locale: 'de' } });
			await waitFor(() => expect(shown(el)).toEqual(['dark', 'de']));
			expect(element()).toBe(el);
			expect(el.client).toBe(client);
		});

		it('without a provider keeps the saved theme, and gives it back after a theme prop', async () => {
			const workspaceId = `${framework.toLowerCase()}-saved-theme`;
			localStorage.setItem(themeKey({ workspaceId }), 'dark');
			const { page, props, element } = await open({ props: { workspaceId } });
			const el = element()!;
			expect(shown(el)).toEqual(['dark', '']);
			expect(el.hasAttribute('host-theme')).toBe(false);
			page.set({ props: { ...props, theme: 'light' } });
			await waitFor(() => expect(shown(el)).toEqual(['light', '']));
			expect(localStorage.getItem(themeKey(props))).toBe('dark');
			page.set({ props });
			await waitFor(() => expect(shown(el)).toEqual(['dark', '']));
			expect(element()).toBe(el);
		});

		it('holds every draft for approval, also in auto, and follows the options', async () => {
			const { page, element } = await open({ assistant: { mode: 'auto' } });
			const assistant = () => page.assistant();
			const pending = () => assistant().state.pending;
			const { client } = element()!;
			const channel = await addChannel(client!);
			const texts = () => client!.workspace.chat.messages(channel.id).map(({ text }) => text);
			const draft = (text: string) =>
				assistant().call('teams_draft_message', {
					target: 'teams',
					params: { channelId: channel.id, text },
				});
			const waits = () => waitFor(() => expect(pending()).toHaveLength(1));
			expect((await assistant().describe()).map(({ name }) => name)).toEqual([
				'teams_list_channels',
				'teams_read_messages',
				'teams_draft_message',
			]);

			const sent = draft('Done');
			await waits();
			expect(pending()[0]).toMatchObject({
				target: 'teams',
				format: 'teams',
				result: { channelId: channel.id, channelName: 'Ops', text: 'Done' },
			});
			expect(texts()).toEqual([]);
			expect(assistant().approve(pending()[0]!.id)).toBe(true);
			expect((await sent).changed).toBe(true);
			expect(texts()).toEqual(['Done']);

			const refused = draft('No');
			await waits();
			assistant().reject(pending()[0]!.id);
			expect((await refused).changed).toBe(false);

			page.set({ assistant: { mode: 'read-only' } });
			await waitFor(() => expect(assistant().state.mode).toBe('read-only'));
			await expect(draft('Never')).rejects.toThrow('turned off');
			page.set({
				assistant: { policy: normalizeAiPolicy({ features: { teamsContext: false } }, []) },
			});
			await waitFor(() => expect(assistant().state.mode).toBe('review'));
			await expect(draft('Never')).rejects.toThrow('not available');
			expect(await assistant().describe()).toEqual([]);

			page.set({ assistant: {} });
			await waitFor(async () => expect(await assistant().describe()).toHaveLength(3));
			const hidden = draft('Workspace gone');
			await waits();
			page.set({ show: false });
			expect((await hidden).changed).toBe(false);
			expect(texts()).toEqual(['Done']);
		});

		it('rejects a waiting draft when the page goes away', async () => {
			const { page: opened, element } = await open();
			const { client } = element()!;
			const { id: channelId } = await addChannel(client!);
			const { call } = opened.assistant();
			const late = call('teams_draft_message', {
				target: 'teams',
				params: { channelId, text: 'Late' },
			});
			await waitFor(() => expect(opened.assistant().state.pending).toHaveLength(1));
			opened.unmount();
			page = undefined;
			expect((await late).changed).toBe(false);
		});
	});
}
