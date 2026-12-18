// @vitest-environment jsdom
import { createXlsxFromSheets, readXlsxRange } from 'ooxml-core/automation';
import { normalizeAiPolicy } from 'ooxml-core/ai';
import { createTeamsClient } from 'ooxml-core/teams';
import { describe, expect, it, vi } from 'vitest';
import { createDemoEditor, demoEditor, type DemoEditorElement } from '../test-support/demo-editor';
import { createAssistantBridge, createEditorAssistant, type AssistantBridge } from './index';

async function sheet(value: string): Promise<DemoEditorElement> {
	const element = createDemoEditor();
	element.bytes = await createXlsxFromSheets([{ name: 'Data', rows: [[value]] }]);
	return element;
}
const cell = async (element: DemoEditorElement) =>
	(await readXlsxRange(element.bytes, 0, 'A1')).cells[0]?.value;
const setA1 = (bridge: Pick<AssistantBridge, 'call'>, target: string, input: string) =>
	bridge.call('xlsx_set_cells', {
		target,
		params: { sheetIndex: 0, cells: [{ address: 'A1', input }] },
	});
const pending = (bridge: AssistantBridge) =>
	vi.waitFor(() => {
		const [edit] = bridge.getSnapshot().pending;
		if (!edit) throw new Error('nothing pending yet');
		return edit;
	});

describe('reading and describing', () => {
	it('describes the tools of mounted editors only, each requiring a target', async () => {
		const bridge = createAssistantBridge();
		expect(await bridge.describe()).toEqual([]);
		const seat = bridge.open('budget', 'xlsx');
		expect(await bridge.describe()).toEqual([]);
		seat.follow(await sheet('a'));
		expect(bridge.getSnapshot().targets).toEqual([{ id: 'budget', format: 'xlsx' }]);
		const tools = await bridge.describe();
		expect(tools.map((tool) => tool.name)).toContain('xlsx_set_cells');
		expect(tools.every((tool) => tool.format === 'xlsx')).toBe(true);
		expect(tools[0]!.inputSchema).toMatchObject({ required: ['target'] });
		expect(() => bridge.open('budget', 'docx')).toThrow('already open');
		seat.release();
		expect(bridge.getSnapshot().targets).toEqual([]);
		expect(() => bridge.open('budget', 'docx')).not.toThrow();
	});

	it('runs reads at once and reports a failed call', async () => {
		const bridge = createAssistantBridge();
		bridge.open('budget', 'xlsx').follow(await sheet('hello'));
		const read = bridge.call('xlsx_read_range', {
			target: 'budget',
			params: { sheetIndex: 0, range: 'A1' },
		});
		expect(bridge.getSnapshot().running).toBe(1);
		expect((await read).result).toMatchObject({ cells: [{ value: 'hello' }] });
		expect(bridge.getSnapshot()).toMatchObject({ running: 0, error: undefined });
		await expect(bridge.call('xlsx_inspect', { target: 'other' })).rejects.toThrow('"other"');
		expect(bridge.getSnapshot().error?.message).toContain('"other"');
	});
});

describe('a host that changes its options object', () => {
	it('decides by the mode the state shows until it is configured again', async () => {
		const element = await sheet('before');
		const policy = normalizeAiPolicy({}, []);
		const options: { mode: 'review' | 'auto'; policy: typeof policy } = { mode: 'review', policy };
		const bridge = createAssistantBridge(options);
		bridge.open('budget', 'xlsx').follow(element);
		options.mode = 'auto';
		policy.enabled = false;
		expect(bridge.getSnapshot().mode).toBe('review');
		const edit = setA1(bridge, 'budget', 'after');
		const { id } = await pending(bridge);
		expect(await cell(element)).toBe('before');
		bridge.configure(options);
		expect(bridge.getSnapshot()).toMatchObject({ mode: 'read-only', pending: [] });
		expect(bridge.approve(id)).toBe(false);
		expect((await edit).changed).toBe(false);
	});

	it('moves the editor when the same object names another id', () => {
		const options = { id: 'plan' };
		const assistant = createEditorAssistant('xlsx', options);
		assistant.follow(createDemoEditor());
		options.id = 'budget';
		expect(assistant.getSnapshot().targets).toEqual([{ id: 'plan', format: 'xlsx' }]);
		assistant.update(options);
		expect(assistant.getSnapshot().targets).toEqual([{ id: 'budget', format: 'xlsx' }]);
		assistant.release();
	});
});

describe('pending edits', () => {
	it('holds an edit until it is approved, then applies it under the current file name', async () => {
		const element = await sheet('before');
		const bridge = createAssistantBridge();
		bridge.open('budget', 'xlsx').follow(element);
		const edit = setA1(bridge, 'budget', 'after');
		const waiting = await pending(bridge);
		expect(waiting).toMatchObject({ target: 'budget', format: 'xlsx', tool: 'xlsx_set_cells' });
		expect(waiting.before).toBeInstanceOf(Uint8Array);
		expect(await cell(element)).toBe('before');
		expect(bridge.approve(waiting.id)).toBe(true);
		expect(bridge.getSnapshot().pending).toEqual([]);
		expect((await edit).changed).toBe(true);
		expect(await cell(element)).toBe('after');
		expect(element.loads).toEqual(['Book.xlsx']);
		expect(bridge.approve(waiting.id)).toBe(false);
	});

	it('discards a rejected edit', async () => {
		const element = await sheet('before');
		const bridge = createAssistantBridge();
		bridge.open('budget', 'xlsx').follow(element);
		const edit = setA1(bridge, 'budget', 'after');
		expect(bridge.reject((await pending(bridge)).id)).toBe(true);
		expect(await edit).toMatchObject({ changed: false, result: { discarded: true } });
		expect(element.loads).toEqual([]);
	});

	it('rejects what is pending when the editor unmounts, and serves the remounted one', async () => {
		const demo = demoEditor();
		const host = document.createElement('div');
		const bridge = createAssistantBridge();
		bridge.open('budget', 'xlsx').follow(demo.handle);
		demo.mount(host, {});
		const first = demo.handle.element;
		first.bytes = (await sheet('first')).bytes;
		const edit = setA1(bridge, 'budget', 'late');
		const { id } = await pending(bridge);
		demo.destroy();
		expect(bridge.getSnapshot()).toMatchObject({ pending: [], targets: [] });
		expect(bridge.approve(id)).toBe(false);
		expect((await edit).changed).toBe(false);
		expect(first.loads).toEqual([]);
		demo.mount(host, {});
		demo.handle.element.bytes = (await sheet('second')).bytes;
		const read = await bridge.call('xlsx_read_range', {
			target: 'budget',
			params: { sheetIndex: 0, range: 'A1' },
		});
		expect(read.result).toMatchObject({ cells: [{ value: 'second' }] });
		demo.destroy();
	});
});

describe('write mode and policy', () => {
	it('applies at once in auto, and refuses in read-only or when the policy says so', async () => {
		const element = await sheet('a');
		const bridge = createAssistantBridge({ mode: 'auto' });
		bridge.open('budget', 'xlsx').follow(element);
		expect((await setA1(bridge, 'budget', 'b')).changed).toBe(true);
		const policy = normalizeAiPolicy({ features: { editFiles: false } }, []);
		bridge.configure({ mode: 'auto', policy });
		expect(bridge.getSnapshot().mode).toBe('read-only');
		await expect(setA1(bridge, 'budget', 'c')).rejects.toThrow('turned off');
		expect((await bridge.describe()).every((tool) => tool.kind === 'read')).toBe(true);
		bridge.configure({ policy: normalizeAiPolicy(undefined, []) });
		expect(await bridge.describe()).toEqual([]);
		await expect(bridge.call('xlsx_inspect', { target: 'budget' })).rejects.toThrow('is off');
		expect(await cell(element)).toBe('b');
	});

	it('rejects what is pending when the mode is tightened', async () => {
		const bridge = createAssistantBridge();
		bridge.open('budget', 'xlsx').follow(await sheet('a'));
		const edit = setA1(bridge, 'budget', 'b');
		await pending(bridge);
		bridge.configure({ mode: 'read-only' });
		expect((await edit).changed).toBe(false);
		expect(bridge.getSnapshot().pending).toEqual([]);
	});

	it('never edits a read-only editor', async () => {
		const element = await sheet('a');
		element.readOnly = true;
		const bridge = createAssistantBridge({ mode: 'auto' });
		bridge.open('budget', 'xlsx').follow(element);
		await expect(setA1(bridge, 'budget', 'b')).rejects.toThrow('read-only');
	});
});

describe('Teams', () => {
	it('holds every draft for a person, also in auto, and obeys the policy', async () => {
		const client = createTeamsClient({
			workspaceId: 'assistant-bridge',
			user: { id: 'ada', name: 'Ada' },
		});
		client.createChannel('Project');
		await new Promise((resolve) => setTimeout(resolve, 0));
		const channelId = client.getState().selectedChannelId;
		const texts = () => client.workspace.chat.messages(channelId).map((message) => message.text);
		const bridge = createAssistantBridge({ mode: 'auto' });
		const seat = bridge.open('team', 'teams');
		seat.follow(client);
		const draft = () =>
			bridge.call('teams_draft_message', { target: 'team', params: { channelId, text: 'Done' } });
		const sent = draft();
		const waiting = await pending(bridge);
		expect(waiting).toMatchObject({ format: 'teams', result: { channelName: 'Project' } });
		expect(texts()).toEqual([]);
		bridge.approve(waiting.id);
		expect((await sent).changed).toBe(true);
		expect(texts()).toEqual(['Done']);
		const dropped = draft();
		await pending(bridge);
		seat.release();
		expect((await dropped).changed).toBe(false);
		expect(texts()).toEqual(['Done']);
		bridge.open('team', 'teams').follow(client);
		bridge.configure({ policy: normalizeAiPolicy({ features: { teamsContext: false } }, []) });
		expect(await bridge.describe()).toEqual([]);
		await expect(draft()).rejects.toThrow('not available');
		client.destroy();
	});
});

describe('createEditorAssistant', () => {
	it('shares a bridge between editors and moves with its id', async () => {
		const bridge = createAssistantBridge();
		const word = createEditorAssistant('docx', { bridge });
		const excel = createEditorAssistant('xlsx', { bridge, id: 'budget' });
		word.follow(createDemoEditor());
		excel.follow(await sheet('a'));
		expect(word.getSnapshot().targets.map(({ id }) => id)).toEqual(['docx', 'budget']);
		excel.update({ bridge, id: 'plan' });
		expect(bridge.getSnapshot().targets.map(({ id }) => id)).toEqual(['docx', 'plan']);
		word.release();
		word.release();
		expect(bridge.getSnapshot().targets.map(({ id }) => id)).toEqual(['plan']);
		excel.update({ mode: 'read-only' });
		expect(excel.bridge).not.toBe(bridge);
		expect(excel.getSnapshot()).toMatchObject({ mode: 'read-only', targets: [{ id: 'xlsx' }] });
		expect(bridge.getSnapshot().targets).toEqual([]);
		excel.release();
	});
});
