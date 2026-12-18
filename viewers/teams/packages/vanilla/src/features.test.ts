import { expect, it, vi } from 'vitest';
import { describeTeamsFeatures } from '../../web-component/src/test-support/features';
import {
	createTeamsAssistant,
	createTeamsCollaboration,
	defineTeamsApp,
	mountTeams,
	type MountedTeams,
	type TeamsApp,
} from './index';

// Plain JavaScript has no tree: the host spreads one defaults object into each mount.
describeTeamsFeatures('Vanilla', (host, initial) => {
	let state = initial;
	let mounted: MountedTeams | undefined;
	let presence: ReturnType<typeof createTeamsCollaboration> | undefined;
	const assistant = createTeamsAssistant(state.assistant);
	const options = () => {
		const { theme, locale } = { ...state.defaults, ...state.props };
		return { ...state.props, ...(theme ? { theme } : {}), ...(locale ? { locale } : {}) };
	};
	const draw = () => {
		if (!state.show && mounted) {
			assistant.follow(null);
			mounted.destroy();
			mounted = undefined;
		} else if (state.show && !mounted) {
			mounted = mountTeams(host, options());
			presence = createTeamsCollaboration(mounted);
			assistant.follow(mounted);
		} else mounted?.update(options());
		assistant.update(state.assistant);
	};
	draw();
	return {
		set(patch) {
			state = { ...state, ...patch };
			draw();
		},
		presence: () => presence!.getSnapshot(),
		assistant: () => ({ ...assistant, state: assistant.getSnapshot() }),
		unmount() {
			assistant.release();
			mounted?.destroy();
		},
	};
});

it('presence and the assistant take a plain <teams-app> element', async () => {
	defineTeamsApp();
	const element = document.createElement('teams-app') as TeamsApp;
	element.userName = 'Ada';
	const presence = createTeamsCollaboration(element);
	const assistant = createTeamsAssistant();
	assistant.follow(element);
	const changed = vi.fn();
	const stop = presence.subscribe(changed);
	expect(presence.getSnapshot().status).toBe('off');
	document.body.append(element);
	await vi.waitFor(() => expect(presence.getSnapshot().active).toBe(true));
	expect(changed).toHaveBeenCalled();
	expect(assistant.getSnapshot().targets).toEqual([{ id: 'teams', format: 'teams' }]);
	stop();
	assistant.release();
	element.remove();
});
