import { readFileSync } from 'node:fs';
import { expect, test, type Locator, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const fixture = (name: string) =>
	readFileSync(new URL(`../../src/core/visio/__fixtures__/${name}`, import.meta.url));

async function open(page: Page, name: string): Promise<Locator> {
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name,
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: fixture(name),
	});
	await expect(page.locator('#file-name')).toHaveText(name);
	return page.locator('visio-viewer');
}
/** The characters of a shape with their formats as they are stored: text, bold, italic, points. */
const stored = (viewer: Locator, id: string) =>
	viewer.evaluate(
		(element, shapeId) =>
			(element as VisioViewerElement)
				.document!.pages[0]!.shapes.find((item) => item.id === shapeId)!
				.text.runs.filter((run) => run.text)
				.map(({ text, bold, italic, fontSize }) =>
					[text, bold ? 'b' : '', italic ? 'i' : '', Math.round(fontSize * 72)].join('/'),
				),
		id,
	);
async function edit(viewer: Locator, page: Page, id: string): Promise<Locator> {
	await viewer.evaluate((element, shapeId) => {
		const target = element as VisioViewerElement;
		const { id: pageId, shapes } = target.document!.pages[0]!;
		const { name } = shapes.find((item) => item.id === shapeId)!;
		target.selectShapes([{ id: shapeId, name, pageId }]);
	}, id);
	await viewer.locator('.viewport').focus();
	await page.keyboard.press('F2');
	const editor = viewer.locator('#edit-text-formatted');
	await expect(editor).toBeFocused();
	return editor;
}
/** Each run as shown: its text, weight, style and size in pixels at 100%. */
const shown = (editor: Locator) =>
	editor.evaluate((box) =>
		Array.from(box.querySelectorAll('span'), (span) => {
			const style = getComputedStyle(span);
			return [
				span.textContent,
				Number(style.fontWeight) > 500 ? 'b' : '',
				style.fontStyle === 'italic' ? 'i' : '',
			].join('/');
		}),
	);

test('shows and edits the text of a shape in its formats', async ({ page }) => {
	const viewer = await open(page, 'partial-formats-native.vsdx');
	// "abCD z" with CD in italics, and a second, right-aligned line with EF underlined at 18 points.
	const editor = await edit(viewer, page, '19');
	expect(await shown(editor)).toEqual(['ab//', 'CD//i', ' z//', 'EF//', 'gh//']);
	await expect(editor.locator('> div').nth(1)).toHaveCSS('text-align', 'end');
	await expect(editor).toHaveRole('textbox');
	await expect(editor).toHaveAccessibleName('Shape text');
	const sizes = await editor.evaluate((box) =>
		Array.from(box.querySelectorAll('span'), (span) => parseFloat(getComputedStyle(span).fontSize)),
	);
	expect(sizes[3]! / sizes[0]!).toBeCloseTo(18 / 11, 1);

	// Typed text takes the format of the character before it, also between two runs.
	await page.keyboard.press('Control+Home');
	for (let step = 0; step < 4; step++) await page.keyboard.press('ArrowRight');
	await page.keyboard.type('xy');
	expect(await shown(editor)).toEqual(['ab//', 'CDxy//i', ' z//', 'EF//', 'gh//']);
	await page.keyboard.press('Backspace');
	await page.keyboard.press('Enter');
	await page.keyboard.type('new');
	// The rest of the line went down with the text typed in front of it.
	await expect(editor.locator('> div')).toHaveText(['abCDx', 'new z', 'EFgh']);

	// Undo and redo what was typed.
	for (let step = 0; step < 3; step++) await page.keyboard.press('Control+z');
	expect((await shown(editor)).slice(0, 3)).toEqual(['ab//', 'CDxy//i', ' z//']);
	await page.keyboard.press('Control+z');
	expect((await shown(editor)).slice(0, 3)).toEqual(['ab//', 'CD//i', ' z//']);
	await page.keyboard.press('Control+Shift+z');
	expect((await shown(editor)).slice(0, 3)).toEqual(['ab//', 'CDxy//i', ' z//']);
	await page.keyboard.press('Escape');
	await expect(editor).toHaveCount(0);
	await expect
		.poll(() => stored(viewer, '19'))
		.toEqual(['ab///11', 'CDxy//i/11', ' z\n///11', 'EF///18', 'gh///11']);
});

test('selects, formats, copies and pastes across formats', async ({ page, context }) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
	const viewer = await open(page, 'partial-formats-native.vsdx');
	const editor = await edit(viewer, page, '19');
	await page.keyboard.press('Control+Home');
	await page.keyboard.press('ArrowRight');
	for (let step = 0; step < 2; step++) await page.keyboard.press('Shift+ArrowRight');
	// "bC" is selected; the textarea behind has the same selection for the other commands.
	await expect
		.poll(() =>
			viewer
				.locator('#edit-text')
				.evaluate((input: HTMLTextAreaElement) => [input.selectionStart, input.selectionEnd]),
		)
		.toEqual([1, 3]);
	await page.keyboard.press('Control+b');
	await expect
		.poll(async () => (await shown(editor)).slice(0, 5))
		.toEqual(['a//', 'b/b/', 'C/b/i', 'D//i', ' z//']);
	// The selection is still there after the text was stored and painted again.
	await page.keyboard.press('Control+c');
	expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('bC');
	await page.keyboard.press('Control+End');
	await page.keyboard.press('Control+v');
	// The copied text keeps its formats.
	const pasted = ['gh//', 'b/b/', 'C/b/i'];
	await expect.poll(async () => (await shown(editor)).slice(-3)).toEqual(pasted);
	// Cut over the line break joins the lines.
	await page.keyboard.press('Control+a');
	await page.keyboard.press('Control+x');
	expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('abCD z\nEFghbC');
	expect((await shown(editor)).join('')).not.toMatch(/[a-z]\//i);
	await page.keyboard.press('Control+z');
	expect((await shown(editor)).slice(0, 3)).toEqual(['a//', 'b/b/', 'C/b/i']);
	await page.keyboard.press('Escape');
	await expect(editor).toHaveCount(0);
	await expect
		.poll(async () => (await stored(viewer, '19')).slice(0, 3))
		.toEqual(['a///11', 'b/b//11', 'C/b/i/11']);
});

test('deletes by word and by line as a plain field does', async ({ page }) => {
	const viewer = await open(page, 'partial-formats-native.vsdx');
	const editor = await edit(viewer, page, '19');
	const text = 'abCD z\nEFgh';
	const behind = viewer.locator('#edit-text');
	const keys = [
		'Control+Delete',
		'Control+Backspace',
		'Control+Shift+Backspace',
		'Delete',
		'Backspace',
	];
	for (const key of keys)
		for (const at of [0, 2, 5, 6, 7, 9, 11]) {
			await page.keyboard.press('Control+Home');
			for (let step = 0; step < at; step++) await page.keyboard.press('ArrowRight');
			await page.keyboard.press(key);
			const changed = await behind.inputValue();
			const caret = await behind.evaluate((input: HTMLTextAreaElement) => input.selectionStart);
			// Undo first: the shape keeps its text for the next key.
			if (changed !== text) await page.keyboard.press('Control+z');
			await expect(behind).toHaveValue(text);
			await page.evaluate(
				([value, start]) => {
					const input = document.createElement('textarea');
					input.id = 'plain';
					input.value = value as string;
					document.body.append(input);
					input.focus();
					input.setSelectionRange(start as number, start as number);
				},
				[text, at],
			);
			const plain = page.locator('#plain');
			await page.keyboard.press(key);
			expect([key, at, changed, caret]).toEqual([
				key,
				at,
				...(await plain.evaluate((input: HTMLTextAreaElement) => [
					input.value,
					input.selectionStart,
				])),
			]);
			await plain.evaluate((input) => input.remove());
			await editor.focus();
		}
});

test('shows a format chosen while typing in a text of one format', async ({ page }) => {
	const viewer = await open(page, 'partial-formats-native.vsdx');
	const box = (await viewer.locator('svg.paper [data-shape-id="18"]').first().boundingBox())!;
	await page.mouse.click(box.x + 4, box.y + 4);
	await page.keyboard.press('F2');
	// "New words" has one format, which the plain field shows.
	await expect(viewer.locator('#edit-text')).toBeFocused();
	await expect(viewer.locator('#edit-text-formatted')).toHaveCount(0);
	await page.keyboard.press('Control+b');
	await page.keyboard.type(' more');
	const editor = viewer.locator('#edit-text-formatted');
	await expect(editor).toBeFocused();
	await expect.poll(() => shown(editor)).toEqual(['New words//', ' more/b/']);
	await page.keyboard.type(' text');
	expect(await shown(editor)).toEqual(['New words//', ' more text/b/']);
	await page.keyboard.press('Escape');
	await expect(editor).toHaveCount(0);
	await expect.poll(() => stored(viewer, '18')).toEqual(['New words///11', ' more text/b//11']);
});

test('composes text of an input method in place', async ({ page }) => {
	const viewer = await open(page, 'partial-formats-native.vsdx');
	const editor = await edit(viewer, page, '19');
	await page.keyboard.press('Control+Home');
	for (let step = 0; step < 4; step++) await page.keyboard.press('ArrowRight');
	const client = await page.context().newCDPSession(page);
	await client.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 });
	await client.send('Input.imeSetComposition', {
		text: 'にほ',
		selectionStart: 2,
		selectionEnd: 2,
	});
	expect((await shown(editor)).slice(0, 3)).toEqual(['ab//', 'CDにほ//i', ' z//']);
	await client.send('Input.insertText', { text: '日本' });
	await page.keyboard.type('!');
	expect((await shown(editor)).slice(0, 3)).toEqual(['ab//', 'CD日本!//i', ' z//']);
	await page.keyboard.press('Control+z');
	await page.keyboard.press('Control+z');
	expect((await shown(editor)).slice(0, 3)).toEqual(['ab//', 'CD//i', ' z//']);
	await page.keyboard.press('Control+y');
	await page.keyboard.press('Escape');
	await expect(editor).toHaveCount(0);
	await expect
		.poll(async () => (await stored(viewer, '19')).slice(0, 2))
		.toEqual(['ab///11', 'CD日本//i/11']);
});

test('stays quick to type in with a long text', async ({ page }) => {
	const viewer = await open(page, 'partial-formats-native.vsdx');
	const lines = 400;
	await viewer.evaluate(async (element, count) => {
		const target = element as VisioViewerElement;
		const pageId = target.document!.pages[0]!.id;
		const text = Array.from({ length: count }, (_, at) => `Line ${at} with some words`).join('\n');
		await target.applyEdits([
			{ type: 'replace-plain-text', pageId, shapeId: '18', text },
			{
				type: 'format-text',
				pageId,
				shapeId: '18',
				bold: true,
				range: { start: 5, end: 9, expectedText: text },
			},
		]);
	}, lines);
	const editor = await edit(viewer, page, '18');
	await expect(editor.locator('> div')).toHaveCount(lines);
	await page.keyboard.press('Control+Home');
	for (let step = 0; step < 7; step++) await page.keyboard.press('ArrowRight');
	const first = await editor.locator('> div').nth(200).elementHandle();
	// The time the page itself needs for a letter, up to the next frame.
	const times = await editor.evaluate(async (box) => {
		const result: number[] = [];
		for (let step = 0; step < 30; step++) {
			const start = performance.now();
			const init = { inputType: 'insertText', data: 'x', bubbles: true, cancelable: true };
			box.dispatchEvent(new InputEvent('beforeinput', init));
			void (box as HTMLElement).offsetHeight;
			result.push(performance.now() - start);
			await new Promise(requestAnimationFrame);
		}
		return result.sort((a, b) => a - b);
	});
	expect((await shown(editor))[1]).toMatch(/x{30}/);
	expect(await first!.evaluate((node) => node.isConnected)).toBe(true);
	expect(times[15]).toBeLessThan(50);
});

test('shows vertical text in its formats down the shape', async ({ page }) => {
	const viewer = await open(page, 'vertical-text-native.vsdx');
	const shapeId = await viewer.evaluate(async (element) => {
		const target = element as VisioViewerElement;
		const { id: pageId, shapes } = target.document!.pages[0]!;
		const { id, text } = shapes.find((item) => item.text.vertical)!;
		const range = { start: 0, end: 2, expectedText: text.plainText };
		await target.applyEdits([{ type: 'format-text', pageId, shapeId: id, bold: true, range }]);
		return id;
	});
	const editor = await edit(viewer, page, shapeId);
	await expect(editor).toHaveCSS('writing-mode', 'vertical-rl');
	const [bold, rest] = await editor
		.locator('span')
		.evaluateAll((spans) => spans.map((span) => span.getBoundingClientRect().toJSON() as DOMRect));
	expect(rest!.top).toBeGreaterThanOrEqual(bold!.bottom - 1);
	expect(Math.abs(rest!.left - bold!.left)).toBeLessThan(3);
	await page.keyboard.press('Control+Home');
	await page.keyboard.press('ArrowDown');
	await page.keyboard.type('z');
	expect((await shown(editor))[0]).toBe('Hzx/b/');
});

test('pastes formatted text from elsewhere, or its text alone', async ({ page, context }) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
	const viewer = await open(page, 'partial-formats-native.vsdx');
	await page.evaluate(() => {
		const html =
			'<p style="text-align:center"><b>Head</b></p><ul><li>one <i>two</i></li></ul><script>1</script>';
		const blob = (type: string, text: string) => new Blob([text], { type });
		return navigator.clipboard.write([
			new ClipboardItem({
				'text/html': blob('text/html', html),
				'text/plain': blob('text/plain', 'Head'),
			}),
		]);
	});
	// A text of one format is edited in a plain field until it gets others.
	const editor = viewer.locator('#edit-text-formatted');
	await viewer.evaluate((element) => {
		const target = element as VisioViewerElement;
		const { id: pageId, shapes } = target.document!.pages[0]!;
		const { id, name } = shapes.find((item) => item.id === '11')!;
		target.selectShapes([{ id, name, pageId }]);
	});
	await viewer.locator('.viewport').focus();
	await page.keyboard.press('F2');
	await expect(viewer.locator('#edit-text')).toBeFocused();
	await page.keyboard.press('Control+a');
	await page.keyboard.press('Control+v');
	await expect(editor.locator('> div')).toHaveText(['Head', 'one two']);
	await expect(editor.locator('> div').first()).toHaveCSS('text-align', 'center');
	await expect(editor.locator('.bullet')).toHaveCount(1);
	// Ctrl+Shift+V and Paste Special take the text alone; Home > Paste takes the formats too.
	await page.keyboard.press('Control+Shift+v');
	await expect(editor.locator('> div').last()).toHaveText('one twoHead');
	await viewer.locator('[command="paste"] .caret').click();
	await viewer.locator('[command="paste-special"]').click();
	await viewer.getByLabel('Unformatted text').check();
	await viewer.locator('[command="paste-special-dialog-ok"]').click();
	await expect(editor.locator('> div').last()).toHaveText('one twoHeadHead');
	await expect(editor).toBeFocused();
	for (let step = 0; step < 2; step++) await page.keyboard.press('Control+z');
	await expect(editor.locator('> div').last()).toHaveText('one two');
	await page.keyboard.press('Escape');
	await expect.poll(() => stored(viewer, '11')).toEqual(['Head\n/b//11', 'one ///11', 'two//i/11']);
	await viewer.locator('.viewport').press('Control+z');
	await expect.poll(() => stored(viewer, '11')).toEqual(['New words///11']);
});

test('shows the character scale while the text is edited', async ({ page }) => {
	const viewer = await open(page, 'character-scale-native.vsdx');
	const width = (locator: Locator) =>
		locator.evaluateAll((items) => {
			const boxes = items.map((item) => item.getBoundingClientRect());
			return Math.max(...boxes.map((box) => box.right)) - Math.min(...boxes.map((box) => box.left));
		});
	const drawn = await width(viewer.locator('svg.paper [data-shape-id="2"] text'));
	const editor = await edit(viewer, page, '2');
	const words = editor.locator('> div > span > span');
	await expect(words).toHaveText(['Red', 'apples', 'and', 'green', 'pears']);
	expect(Math.abs((await width(words)) - drawn)).toBeLessThan(2);
	// The insertion point passes each character once.
	await page.keyboard.press('Control+Home');
	for (let step = 0; step < 5; step++) await page.keyboard.press('ArrowRight');
	await page.keyboard.type('x');
	await expect(editor).toHaveText('Red axpples and green pears');
});

test('takes back with Ctrl+Z what Home > Cut took out of a plain text', async ({
	page,
	context,
}) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
	const viewer = await open(page, 'partial-formats-native.vsdx');
	await viewer.evaluate((element) => {
		const target = element as VisioViewerElement;
		const { id: pageId, shapes } = target.document!.pages[0]!;
		const { id, name } = shapes.find((item) => item.id === '11')!;
		target.selectShapes([{ id, name, pageId }]);
	});
	await viewer.locator('.viewport').focus();
	await page.keyboard.press('F2');
	const field = viewer.locator('#edit-text');
	await expect(field).toBeFocused();
	const text = await field.inputValue();
	await page.keyboard.press('Control+a');
	await viewer.locator('[command="cut"] button').click();
	await expect(field).toHaveValue('');
	await expect(field).toBeFocused();
	await page.keyboard.press('Control+z');
	await expect(field).toHaveValue(text);
});
