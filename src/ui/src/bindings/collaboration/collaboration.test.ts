// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { UpdateRefusedError, type CollaborationOptions } from 'ooxml-core/collab/light';
import type { TeamsState } from 'ooxml-core/teams';
import { createDemoEditor, demoEditor, type DemoEditorElement } from '../test-support/demo-editor';
import {
	COLLABORATION_PROP_MESSAGE,
	createEditorCollaboration,
	teamsCollaboration,
	type EditorCollaboration,
} from './index';
import { SHARED, type CollaborationMarks } from './marks';

const room = (roomId: string): CollaborationOptions => ({ roomId });
function follow(element: DemoEditorElement): EditorCollaboration {
	const controller = createEditorCollaboration();
	controller.follow(element);
	return controller;
}

describe('join and leave', () => {
	it('joins, reports the room and leaves', async () => {
		const element = createDemoEditor();
		const controller = follow(element);
		const changed = vi.fn();
		controller.subscribe(changed);
		expect(controller.getSnapshot()).toMatchObject({ mounted: true, status: 'off', owner: 'none' });
		const joined = controller.join(room('plan'));
		expect(controller.getSnapshot()).toMatchObject({ joining: true, owner: 'join' });
		element.openRoom('collaborator');
		expect(await joined).toMatchObject({
			active: true,
			joining: false,
			owner: 'join',
			roomId: 'plan',
			role: 'collaborator',
			peers: [{ name: 'Grace' }],
		});
		const before = controller.getSnapshot();
		element.announce();
		expect(controller.getSnapshot()).toBe(before);
		expect(controller.reconnect()).toBe(true);
		expect(element.reconnects).toBe(1);
		expect(controller.leave()).toBe(true);
		expect(element.collaboration).toBeNull();
		expect(controller.getSnapshot()).toMatchObject({ active: false, owner: 'none' });
		expect(controller.leave()).toBe(false);
		expect(controller.reconnect()).toBe(false);
	});

	it('is idempotent for the same options and moves for others', async () => {
		const element = createDemoEditor();
		const controller = follow(element);
		const first = room('one');
		const joining = controller.join(first);
		expect(controller.join(first)).toBe(joining);
		const second = controller.join(room('two'));
		await expect(joining).rejects.toMatchObject({ name: 'AbortError' });
		element.openRoom();
		expect((await second).roomId).toBe('two');
	});

	it('waits for an editor that is not mounted, and leave cancels the wait', async () => {
		const controller = createEditorCollaboration();
		const joined = controller.join(room('early'));
		expect(controller.getSnapshot()).toMatchObject({ mounted: false, joining: true });
		expect(controller.leave()).toBe(true);
		await expect(joined).rejects.toMatchObject({ name: 'AbortError' });
		const again = controller.join(room('early'));
		const element = createDemoEditor();
		controller.follow(element);
		element.openRoom();
		expect((await again).roomId).toBe('early');
	});

	it('reports a failed join and clears the room it asked for', async () => {
		const element = createDemoEditor();
		const controller = follow(element);
		const joined = controller.join(room('bad room'));
		element.fail(new Error('Invalid room'));
		await expect(joined).rejects.toThrow('Invalid room');
		expect(element.collaboration).toBeNull();
		expect(controller.getSnapshot()).toMatchObject({ joining: false, owner: 'none' });
		expect(controller.getSnapshot().error?.message).toBe('Invalid room');
		void controller.join(room('good'));
		expect(controller.getSnapshot().error).toBeUndefined();
	});

	it('reports a refused update, in either event shape, but not an unrelated failure', () => {
		const element = createDemoEditor();
		const controller = follow(element);
		element.fail(new Error('Not a document'));
		expect(controller.getSnapshot().error).toBeUndefined();
		void controller.join(room('plan'));
		element.openRoom();
		element.fail(new Error('Not a document'));
		expect(controller.getSnapshot().error).toBeUndefined();
		const refused = new UpdateRefusedError('too-large', 'update');
		element.dispatchEvent(new CustomEvent('workbook-error', { detail: { error: refused } }));
		expect(controller.getSnapshot().error).toBe(refused);
	});
});

describe('precedence', () => {
	it('refuses to join or leave while the collaboration prop holds a room', async () => {
		const element = createDemoEditor();
		const prop = room('from-prop');
		element.collaboration = prop;
		element.openRoom();
		const controller = follow(element);
		expect(controller.getSnapshot()).toMatchObject({ owner: 'prop', active: true });
		await expect(controller.join(room('mine'))).rejects.toThrow(COLLABORATION_PROP_MESSAGE);
		expect(controller.getSnapshot().error?.message).toBe(COLLABORATION_PROP_MESSAGE);
		expect(controller.leave()).toBe(false);
		expect(element.collaboration).toBe(prop);
	});

	it('lets a prop set later take the room over, and does not come back when it is cleared', async () => {
		const element = createDemoEditor();
		const controller = follow(element);
		const joined = controller.join(room('mine'));
		element.collaboration = room('from-prop');
		element.openRoom();
		await expect(joined).rejects.toThrow(COLLABORATION_PROP_MESSAGE);
		expect(controller.getSnapshot()).toMatchObject({ owner: 'prop', roomId: 'from-prop' });
		element.collaboration = null;
		expect(controller.getSnapshot()).toMatchObject({ owner: 'none', joining: false });
	});

	it('prefers the prop of an editor mounted after the join', async () => {
		const controller = createEditorCollaboration();
		const joined = controller.join(room('mine'));
		const element = createDemoEditor();
		element.collaboration = room('from-prop');
		controller.follow(element);
		await expect(joined).rejects.toThrow(COLLABORATION_PROP_MESSAGE);
		expect(element.collaboration.roomId).toBe('from-prop');
	});

	it('does not replace a room the user shared in the editor, but can leave it', async () => {
		const element = createDemoEditor();
		element.openRoom();
		const controller = follow(element);
		expect(controller.getSnapshot().owner).toBe('editor');
		await expect(controller.join(room('mine'))).rejects.toThrow('Leave the current');
		expect(controller.leave()).toBe(true);
		expect(controller.getSnapshot().active).toBe(false);
	});

	it('tells a room the Share dialog put in the property from the prop', async () => {
		const element: DemoEditorElement & CollaborationMarks = createDemoEditor();
		const share = () => {
			const shared = room('from-dialog');
			element[SHARED] = shared;
			element.collaboration = shared;
		};
		const controller = follow(element);
		const joined = controller.join(room('mine'));
		share();
		element.openRoom();
		await expect(joined).rejects.toThrow('Leave the current');
		expect(controller.getSnapshot()).toMatchObject({ owner: 'editor', active: true });
		await expect(controller.join(room('mine'))).rejects.toThrow('Leave the current');
		expect(controller.leave()).toBe(true);
		expect(element.collaboration).toBeNull();
		// The mark stays with the options it was made for: a host's own are the prop again.
		share();
		element.collaboration = room('from-prop');
		expect(follow(element).getSnapshot().owner).toBe('prop');
	});
});

describe('following', () => {
	it('rejoins a remounted editor and keeps the room when released', async () => {
		const demo = demoEditor();
		const host = document.createElement('div');
		const controller = createEditorCollaboration();
		controller.follow(demo.handle);
		expect(controller.getSnapshot().mounted).toBe(false);
		demo.mount(host, {});
		const options = room('plan');
		const joined = controller.join(options);
		demo.handle.element.openRoom();
		await joined;
		demo.destroy();
		expect(controller.getSnapshot()).toMatchObject({ mounted: false, active: false });
		demo.mount(host, {});
		const { element } = demo.handle;
		expect(element.collaboration).toBe(options);
		element.openRoom();
		controller.release();
		expect(element.collaboration).toBe(options);
		// Another controller still sees that a join, not the prop, holds the room.
		const panel = follow(element);
		expect(panel.getSnapshot().owner).toBe('join');
		expect(panel.leave()).toBe(true);
		expect(element.collaboration).toBeNull();
		demo.destroy();
	});

	it('drops the join when the user stops sharing in the editor', async () => {
		const element = createDemoEditor();
		const controller = follow(element);
		const joined = controller.join(room('plan'));
		element.openRoom();
		await joined;
		element.stopCollaboration();
		controller.follow(null);
		controller.follow(element);
		expect(element.collaboration).toBeNull();
	});

	// What a product's binding does on unmount, seen by a hook that follows the element itself.
	it('rejoins through the next element when the last one left the room as it was unmounted', async () => {
		const first = document.body.appendChild(createDemoEditor());
		const controller = follow(first);
		const options = room('plan');
		const joined = controller.join(options);
		first.openRoom();
		await joined;
		first.stopCollaboration();
		first.remove();
		await Promise.resolve();
		controller.follow(null);
		const second = createDemoEditor();
		controller.follow(second);
		expect(second.collaboration).toBe(options);
	});

	it('does not join through the next element after the user stopped sharing', async () => {
		const first = document.body.appendChild(createDemoEditor());
		const controller = follow(first);
		const options = room('plan');
		const joined = controller.join(options);
		first.stopCollaboration();
		first.openRoom();
		await expect(joined).rejects.toMatchObject({ name: 'AbortError' });
		expect(controller.getSnapshot()).toMatchObject({ joining: false, owner: 'editor' });
		first.stopCollaboration();
		void controller.join(options);
		first.openRoom();
		first.stopCollaboration();
		// Joining again at once is a new join, not the one the user just left.
		void controller.join(options);
		expect(first.collaboration).toBe(options);
		first.openRoom();
		first.stopCollaboration();
		await Promise.resolve();
		first.remove();
		const second = createDemoEditor();
		controller.follow(second);
		expect(second.collaboration).toBeNull();
	});
});

describe('teamsCollaboration', () => {
	it('reads presence and connection, one result per snapshot', () => {
		const people = [
			{ name: 'Ada', self: true },
			{ name: 'Grace', self: false },
		];
		const state = {
			status: 'connected',
			mode: 'server',
			moderator: false,
			people,
			schema: { state: 'unsupported-schema' },
		} as unknown as TeamsState;
		expect(teamsCollaboration(state)).toEqual({
			active: true,
			status: 'connected',
			mode: 'server',
			people,
			peers: [people[1]],
			role: 'member',
			readOnly: true,
		});
		expect(teamsCollaboration(state)).toBe(teamsCollaboration(state));
		expect(teamsCollaboration(null)).toMatchObject({ active: false, status: 'off', people: [] });
	});
});
