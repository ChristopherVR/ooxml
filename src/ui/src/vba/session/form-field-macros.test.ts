import { createVbaProjectModel } from 'ooxml-core/vba';
import { afterEach, describe, expect, it } from 'vitest';
import { testVbaWorker } from '../__fixtures__/worker';
import { VBA_TRUST_EVENTS } from '../index';
import { VbaDocumentSession } from './index';

const sessions: VbaDocumentSession[] = [];
afterEach(() => {
	for (const session of sessions.splice(0)) session.dispose();
	document.body.replaceChildren();
});

const CODE = [
	'Sub Leave()',
	'MsgBox "left"',
	'End Sub',
	'Sub Enter()',
	'MsgBox "entered"',
	'End Sub',
].join('\r\n');

async function mount(readOnly = false) {
	const project = createVbaProjectModel('word');
	project.setModuleCode(project.addModule('standard').name, CODE);
	let starts = 0;
	const messages: string[] = [];
	const notices = document.createElement('div');
	document.body.append(notices);
	const session = new VbaDocumentSession({
		product: 'word',
		appName: 'Microsoft Word',
		dialogs: document.body,
		notices,
		fileName: () => 'Form.docm',
		locale: () => 'en',
		readOnly: () => readOnly,
		onChange: () => undefined,
		onNotice: (text) => messages.push(text),
		startWorker: () => {
			starts++;
			return testVbaWorker();
		},
	});
	sessions.push(session);
	await session.loadResult(async () => ({ status: 'ok', project }));
	const enable = () =>
		notices
			.querySelector('office-ui-vba-trust-bar')!
			.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
	return { session, enable, messages, starts: () => starts };
}

const box = () => document.querySelector('office-ui-vba-msgbox');

describe('form field macros', () => {
	it('never run, ask or queue before the user enables the macros', async () => {
		const { session, enable, messages, starts } = await mount();
		session.formFieldMacros(['Leave', 'Enter']);
		enable();
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(starts()).toBe(0);
		expect(messages).toEqual([]);
		expect(box()).toBeNull();
	});

	it('run once enabled, and only procedures the project has', async () => {
		const { session, enable, messages, starts } = await mount();
		enable();
		session.formFieldMacros(['Missing', 'MsgBox "x"', 'Other.Leave']);
		expect(starts()).toBe(0);
		session.formFieldMacros(['LEAVE', 'Enter']);
		await expect.poll(box).not.toBeNull();
		expect(starts()).toBe(1);
		expect(messages).toEqual([]);
	});

	it('do not run in a read-only document', async () => {
		const { session, enable, starts } = await mount(true);
		enable();
		session.formFieldMacros(['Leave']);
		expect(starts()).toBe(0);
	});
});
