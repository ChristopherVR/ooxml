// Browser checks for the assistant's workspace features: the assistant stays off without an AI
// configuration, files upload from the Attach menu, a tab dropped on the chat is attached, tabs
// reorder, a shared chat syncs between two users without cards or file text reaching the other,
// and a document showing suggestions is neither downloaded nor saved by a follow-up message.
// Run against a preview of suite-dist:
//   SUITE_URL=http://localhost:8123 node scripts/suite/suite-chat-check.mjs
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';
import { fileCommand, ribbonLayoutInit } from './suite-check-init.mjs';
const root = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const require = createRequire(join(root, 'e2e/docx/package.json'));
const { chromium } = require('@playwright/test');
const { createDocx } = await import('../../src/core/dist/automation/index.mjs');
const base = process.env.SUITE_URL ?? 'http://localhost:8123';
const browser = await chromium.launch({ headless: true });
const errors = [];
const watch = (page) => page.on('pageerror', (error) => errors.push(error.message));
try {
	// Without a configuration the suite has no assistant and opens on its files.
	const plain = await browser.newContext({ viewport: { width: 1280, height: 900 } });
	await plain.route('**/ai-config.json', (route) => route.fulfill({ status: 404, body: '' }));
	await plain.addInitScript(ribbonLayoutInit);
	const off = await plain.newPage();
	watch(off);
	await off.goto(base);
	await off.locator('[data-create="docx"]').waitFor();
	await off.waitForFunction(() => document.body.dataset.ai === 'off');
	for (const selector of ['#home-ask', '#assistant-toggle', '#rail [data-chat]'])
		assert.equal(await off.locator(selector).isVisible(), false, `${selector} is hidden`);
	await off.goto(`${base}/#/chat`);
	await off.waitForFunction(() => location.hash === '#/');
	await plain.close();
	console.log('No configuration: no assistant, the suite opens on its files');

	const context = await browser.newContext({ viewport: { width: 1280, height: 900 } });
	await context.addInitScript(ribbonLayoutInit);
	// Every page records what it posts to the shared-chat room (same-browser rooms sync over
	// BroadcastChannel), so the check can show what reaches the room.
	await context.addInitScript(() => {
		const Native = globalThis.BroadcastChannel;
		const wire = (globalThis.__roomWire = []);
		globalThis.BroadcastChannel = class extends Native {
			postMessage(message) {
				const bytes = message?.data;
				if (bytes instanceof Uint8Array) wire.push(new TextDecoder('latin1').decode(bytes));
				super.postMessage(message);
			}
		};
	});
	const page = await context.newPage();
	watch(page);
	await page.goto(base);
	await page.locator('[data-create="docx"]').waitFor();
	await page.locator('#rail [data-chat]').click();
	await page.locator('#chat-input').waitFor();

	// Upload from the Attach menu: an Office file joins the library, a text file becomes a note.
	const brief = Buffer.from(await createDocx(['Launch brief', 'Ships in November.']));
	const chooser = page.waitForEvent('filechooser');
	await page.locator('#chat-context').click();
	await page.getByRole('menuitem', { name: 'Upload from this device...' }).click();
	await (
		await chooser
	).setFiles([
		{ name: 'Brief.docx', mimeType: 'application/octet-stream', buffer: brief },
		{
			name: 'notes.txt',
			mimeType: 'text/plain',
			buffer: Buffer.from('Budget is 4200.\nOwner: Ada'),
		},
	]);
	await page.locator('#chat-scope .chat-chip', { hasText: 'Brief.docx' }).waitFor();
	await page.locator('#chat-scope .chat-chip', { hasText: 'notes.txt' }).waitFor();
	await page.locator('#chat-input').fill('Describe the attached files');
	await page.locator('#chat-send').click();
	await page.locator('.chat-msg.from-assistant', { hasText: 'notes.txt' }).waitFor();
	await page.locator('.chat-msg.from-assistant', { hasText: 'Brief.docx' }).waitFor();
	console.log('Uploaded a Word file and a text note from the Attach menu');

	// Open two documents, reorder their tabs, then drop one on the assistant to attach it.
	for (const kind of ['xlsx', 'pptx']) {
		await page.locator('#rail [data-home]').click();
		await page.locator(`[data-create="${kind}"]`).first().click();
		await page
			.locator('.file-tab')
			.nth(kind === 'xlsx' ? 0 : 1)
			.waitFor();
	}
	const names = () =>
		page.locator('.file-tab [role=tab]').evaluateAll((tabs) => tabs.map((t) => t.textContent));
	const before = await names();
	await page.locator('.file-tab').last().locator('[role=tab]').focus();
	await page.keyboard.press('Control+Shift+ArrowLeft');
	assert.deepEqual(await names(), [...before].reverse(), 'Ctrl+Shift+Left moves the tab');
	await page
		.locator('.file-tab')
		.last()
		.dragTo(page.locator('.file-tab').first(), {
			targetPosition: { x: 4, y: 8 },
		});
	assert.deepEqual(await names(), before, 'dragging puts the tab back');
	console.log('Tabs reorder by keyboard and by dragging');

	await page.locator('#assistant-toggle').click();
	await page.locator('#ai-input').waitFor();
	for (const chip of await page.locator('#ai-scope [data-detach]').all()) await chip.click();
	const dropped = await page.locator('.file-tab').first().getAttribute('data-tab');
	await page.locator('.file-tab').first().dragTo(page.locator('#assistant-chat .chat-composer'));
	await page.locator('#ai-scope .chat-chip').first().waitFor();
	const attachedName = await page.locator('.file-tab').first().locator('[role=tab]').textContent();
	assert.match(
		attachedName,
		new RegExp((await page.locator('#ai-scope .chat-chip').first().textContent()).slice(0, 8)),
	);
	assert.ok(dropped);
	console.log('Dropping a tab on the assistant attaches it');

	// Share a chat with a proposal for a file holding private text, then join it as someone else.
	const canary = 'canary clause 7741 stays private';
	await page.goto(`${base}/#/chat`);
	await page.locator('[data-chat-new]').click();
	const detachAll = async () => {
		for (let i = 0; i < 40; i++) {
			const left = await page.evaluate(() => {
				const chip = document.querySelector('#chat-scope [data-detach]');
				chip?.click();
				return Boolean(chip);
			});
			if (!left) return;
			await page.waitForTimeout(100);
		}
		throw new Error('The attachments could not be removed');
	};
	await detachAll();
	const contract = page.waitForEvent('filechooser');
	await page.locator('#chat-context').click();
	await page.getByRole('menuitem', { name: 'Upload from this device...' }).click();
	await (
		await contract
	).setFiles({
		name: 'Contract.docx',
		mimeType: 'application/octet-stream',
		buffer: Buffer.from(await createDocx(['payment terms', canary])),
	});
	await page.locator('#chat-scope .chat-chip', { hasText: 'Contract.docx' }).waitFor();
	await page.locator('#chat-input').fill('Title-case this document');
	await page.locator('#chat-send').click();
	await page.locator('.chat-msg.from-assistant .ai-proposal').waitFor();
	// A reply describing an attached file quotes it, as replies may; this one attaches nothing.
	await detachAll();
	await page.locator('#chat-input').fill('Create a 5-slide presentation about our product launch');
	await page.locator('#chat-send').click();
	const draft = page.locator('.chat-msg.from-assistant .ai-create-card');
	await draft.getByText('Review draft').click();
	await draft.locator('img[alt^="Slide 1."]').waitFor();
	const nextSlide = draft.getByRole('button', { name: 'Next', exact: true });
	await nextSlide.click();
	await draft.locator('img[alt="Slide 2. The plan has three phases"]').waitFor();
	await draft.getByText('View slide text and speaker notes').click();
	await draft.getByText('Weeks 1-2: Discover: Interview users').waitFor();
	await draft.getByText(/Confirm who owns each phase/).waitFor();
	await nextSlide.click();
	await nextSlide.click();
	const plan = draft.locator('img[alt="Slide 4. Each phase ends with a decision"]');
	await plan.waitFor();
	assert.ok(await plan.evaluate((img) => img.complete && img.naturalWidth > 0));
	const zoom = draft.getByRole('button', { name: /^Enlarge slide 4/ });
	await zoom.press('Enter');
	assert.equal(await zoom.getAttribute('aria-pressed'), 'true');
	assert.ok(await plan.evaluate((img) => img.clientWidth >= 1200));
	await zoom.press('Space');
	assert.equal(await zoom.getAttribute('aria-pressed'), 'false');
	await draft.getByText('View table values').click();
	assert.equal(await draft.locator('th').first().textContent(), 'Phase');
	await draft.getByText('Review draft').click();
	assert.ok(await draft.getByRole('button', { name: /^Create/ }).isVisible());
	console.log('A new deck renders inside the draft card with native table data and notes');
	await page.locator('[data-chat-share]').click();
	const link = await page.locator('input[name=link]').inputValue();
	assert.match(link, /#\/chat\/join\/aichat-[0-9a-f]{32}$/u);
	await page.locator('#dialog-close').click();
	await page.locator('#chat-people').waitFor();

	// The guest is another profile (another user) in the same browser, so the room syncs.
	const guest = await context.newPage();
	watch(guest);
	await guest.addInitScript(() => {
		const key = 'ooxml-suite-profiles-v1';
		const state = JSON.parse(localStorage.getItem(key));
		if (!state.profiles.some((p) => p.id === 'guest'))
			state.profiles.push({
				id: 'guest',
				userId: 'guest-user',
				name: 'Guest',
				email: '',
				organization: 'Personal workspace',
				title: '',
				photo: '',
			});
		state.active = 'guest';
		localStorage.setItem(key, JSON.stringify(state));
	});
	await guest.goto(link);
	const guestReply = guest.locator('.chat-msg.from-assistant', { hasText: 'title-case' });
	await guestReply.locator('.chat-note', { hasText: 'Only they can review and apply' }).waitFor();
	await guest
		.locator('.chat-msg.from-assistant .chat-note', { hasText: 'new file was proposed' })
		.waitFor();
	await guest.locator('.chat-msg.from-user', { hasText: 'Contract.docx' }).waitFor();
	assert.equal(await guest.locator('.ai-proposal, .ai-create-card').count(), 0, 'no cards');
	assert.doesNotMatch(await guest.locator('#chat-messages').innerText(), /canary/u);
	await page.locator('#chat-people', { hasText: 'other' }).waitFor();
	// Joining reads none of the history aloud; what arrives afterwards is announced politely.
	assert.equal(await guest.locator('#chat-reply-status').textContent(), '');
	await page.evaluate(() => {
		const status = document.getElementById('chat-reply-status');
		globalThis.heard = [];
		new MutationObserver(() => globalThis.heard.push(status.textContent)).observe(status, {
			childList: true,
			characterData: true,
			subtree: true,
		});
	});
	await guest.locator('#chat-input').fill('Make a budget workbook for the launch');
	await guest.locator('#chat-send').click();
	await guest.locator('.chat-msg.from-assistant .ai-create-card').waitFor();
	const hostSees = page.locator('.chat-msg.from-assistant', { hasText: 'budget.xlsx' });
	await hostSees.locator('.chat-note', { hasText: 'new file was proposed' }).waitFor();
	assert.equal(
		await hostSees.locator('.ai-create-card').count(),
		0,
		"no card for the guest's file",
	);
	// The asker keeps their own cards, and nothing in the room quotes the file.
	assert.ok(await page.locator('.chat-msg.from-assistant .ai-proposal').isVisible());
	// Each page posts only its own messages.
	for (const [who, tab, own] of [
		['host', page, /Title-case this document/u],
		['guest', guest, /Make a budget workbook/u],
	]) {
		const wire = await tab.evaluate(() => globalThis.__roomWire.join(''));
		assert.match(wire, own, `${who} posted its messages to the room`);
		if (who === 'guest')
			assert.doesNotMatch(wire, /Title-case this document/u, 'guest rewrote rows');
		assert.doesNotMatch(wire, /canary/iu, `${who} leaked file text`);
	}
	const heard = await page.waitForFunction(
		() => globalThis.heard.includes('Assistant replied') && globalThis.heard,
	);
	const said = await heard.jsonValue();
	assert.equal(await page.locator('#chat-reply-status').getAttribute('role'), 'status');
	assert.ok(
		said.some((text) => /: Make a budget workbook for the launch$/u.test(text)),
		said.join(' | '),
	);
	console.log(
		'A shared chat synced between two users and announced arrivals; only the asker saw cards; no file text reached the room',
	);
	await guest.close();
	await page.evaluate(() => {
		const key = 'ooxml-suite-profiles-v1';
		const state = JSON.parse(localStorage.getItem(key));
		state.active = 'default';
		localStorage.setItem(key, JSON.stringify(state));
	});

	// Suggestions show inside the document: Word as tracked changes, PowerPoint in place.
	await page.locator('#rail [data-home]').click();
	await page.locator('#file-input').setInputFiles({
		name: 'Plain brief.docx',
		mimeType: 'application/octet-stream',
		buffer: Buffer.from(await createDocx(['launch brief', 'ships in november.'])),
	});
	await page.locator('docx-editor').last().waitFor();
	const pane = page.locator('#assistant');
	if (await pane.isHidden()) await page.locator('#assistant-toggle').click();
	// A new chat starts with the document on screen attached.
	await page.locator('#ai-new').click();
	await page.locator('#ai-scope .chat-chip', { hasText: 'Plain brief.docx' }).waitFor();
	await page.locator('#ai-input').fill('Title-case this document');
	await page.locator('#ai-send').click();
	await pane.getByRole('button', { name: 'Review in document' }).click();
	const redline = page.locator('docx-editor .dve-revision-insert', {
		hasText: 'Ships In November.',
	});
	await redline.waitFor();
	await page.locator('docx-editor .dve-revision-delete').first().waitFor();
	await page.screenshot({ path: join(process.env.TEMP ?? root, 'ooxml-suite-review-word.png') });
	// While the suggestions show, the file is neither downloaded nor saved by a follow-up message.
	const refusesWhileReviewing = async () => {
		await fileCommand(page, 'download');
		await page
			.locator('#workspace-errors li', { hasText: "showing the assistant's suggestions" })
			.waitFor();
		await page.locator('#dismiss-workspace-errors').click();
	};
	await refusesWhileReviewing();
	await page.locator('#ai-input').fill('Describe the attached files');
	await page.locator('#ai-send').click();
	const described = pane.locator('.chat-msg.from-assistant:not(.streaming)', {
		hasText: 'Here is what I can see',
	});
	await described.waitFor();
	assert.match(await described.innerText(), /launch brief/u, 'the follow-up read the saved file');
	assert.doesNotMatch(await described.innerText(), /Launch Brief/u, 'the preview was not saved');
	await redline.waitFor();
	await page.locator('.review-panel').getByRole('button', { name: 'Accept all' }).click();
	await page.locator('.review-panel').waitFor({ state: 'detached' });
	await page.locator('docx-editor', { hasText: 'Ships In November.' }).waitFor();
	assert.equal(await page.locator('docx-editor .dve-revision-insert').count(), 0);
	console.log('Word suggestions showed as tracked changes and were accepted');

	await page.locator('#ai-new').click();
	await page.locator('#ai-input').fill('Create a three-slide presentation about the launch plan');
	await page.locator('#ai-send').click();
	await pane.getByRole('button', { name: /^Create/u }).click();
	await page.locator('.pptxv').last().waitFor();
	// A new chat starts with the document on screen attached.
	await page.locator('#ai-new').click();
	await page.locator('#ai-input').fill('Title-case this deck');
	await page.locator('#ai-send').click();
	await pane.getByRole('button', { name: 'Review in document' }).click();
	const panel = page.locator('.review-panel');
	await panel.waitFor();
	const count = await panel.locator('.review-item').count();
	assert.ok(count > 1, 'the deck has several suggestions');
	await panel.locator('.review-toggle').first().click();
	await panel.locator('.review-item.skipped').waitFor();
	await page.screenshot({ path: join(process.env.TEMP ?? root, 'ooxml-suite-review-deck.png') });
	await refusesWhileReviewing();
	await panel.getByRole('button', { name: 'Apply kept changes' }).click();
	await panel.waitFor({ state: 'detached' });
	await pane.getByText(`Applied ${count - 1} suggestion`).waitFor();
	console.log('PowerPoint suggestions showed in place; one was undone and the rest applied');
	assert.deepEqual(errors, []);
	await context.close();
} finally {
	await browser.close();
}
