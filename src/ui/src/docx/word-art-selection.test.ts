// @vitest-environment jsdom
// WordArt that was made in Word: edited in the dialog, from Print Layout and Draft alike, as one
// undo step, and recorded in its box while changes are tracked.
import { describe, expect, it, vi } from 'vitest';
import type { InlineImage, Paragraph } from 'ooxml-core/docx';
import { undo } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import { openPackage, openStory, packageOf, setUpEditors } from './__fixtures__/picture-stories';
import { mergeWordArt, selectedWordArt, wordArtNow } from './word-art-selection';

setUpEditors();

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const HEADER_NS = [
	['w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'],
	['wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
	['a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
]
	.map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
	.join(' ');
const EFFECTS = `<w14:textOutline ${W14} w14:w="12700" w14:cmpd="dbl"><w14:solidFill><w14:schemeClr w14:val="accent2"/></w14:solidFill><w14:prstDash w14:val="dash"/></w14:textOutline>`;
const BOX = `<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:drawing><wp:inline><wp:extent cx="2540000" cy="762000"/><wp:docPr id="7" name="WordArt 7"/><a:graphic><a:graphicData uri="${WPS}"><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:sz w:val="64"/>${EFFECTS}</w:rPr><w:t>Style 1</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr rot="0"><a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

async function openWordArt(settings = '') {
	const opened = await openPackage(await packageOf({ body: BOX, bodyRels: '', settings }));
	const { view, core } = opened;
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'image') at = pos;
	});
	view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, at)));
	const selected = () => selectedWordArt(view.state, core.model)!;
	return { ...opened, at, selected };
}
const openDialog = (root: ShadowRoot) =>
	vi.waitFor(() => {
		const found = [...root.querySelectorAll('office-ui-dialog')].find(
			(item) => item.querySelector('input,textarea') && item.hasAttribute('open'),
		);
		if (!found) throw new Error('The dialog is not open.');
		return found;
	});
const imageOf = (blocks: readonly unknown[]): InlineImage =>
	(blocks[0] as Paragraph).runs.find((run) => run.image)!.image!;

describe('WordArt made in Word', () => {
	it('takes another text and colour in one undo step, and saves nothing else', async () => {
		const { view, selected, save, at } = await openWordArt();
		const before = view.state.doc.nodeAt(at)!;
		const { text, style } = selected();
		expect(text).toBe('Style 1');
		expect(style.warp?.preset).toBe('textWave1');
		selected().apply(view, { text: 'Sales', style: { ...style, outline: '00FF00' } });
		expect(selected().text).toBe('Sales');
		const { zip } = await save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toMatch(/<w:t[^>]*>Sales<\/w:t>/);
		expect(xml).toContain('<w14:srgbClr w14:val="00FF00"/>');
		expect(xml).toContain('<w14:prstDash w14:val="dash"/>');
		expect(xml).toContain('prst="textWave1"');
		undo(view.state, view.dispatch);
		expect(view.state.doc.nodeAt(at)!.eq(before)).toBe(true);
	});

	it('records a changed text inside the box while changes are tracked', async () => {
		const { view, selected, save } = await openWordArt('<w:trackRevisions/>');
		selected().apply(view, { text: 'Style 25', style: selected().style });
		expect(selected().text).toBe('Style 25');
		const { model, zip } = await save();
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml.match(/<w:drawing>/g)).toHaveLength(1);
		const [paragraph] = imageOf(model.blocks).textBoxContent!.blocks as Paragraph[];
		expect(paragraph!.runs.map(({ text, revision }) => [text, revision?.kind])).toEqual([
			['Style ', undefined],
			['1', 'delete'],
			['25', 'insert'],
		]);
	});

	it('records a changed emoji as a whole character', async () => {
		const { view, selected, save } = await openWordArt('<w:trackRevisions/>');
		selected().apply(view, { text: 'Style \u{1F600}', style: selected().style });
		selected().apply(view, { text: 'Style \u{1F601}', style: selected().style });
		const { model } = await save();
		const [paragraph] = imageOf(model.blocks).textBoxContent!.blocks as Paragraph[];
		const text = paragraph!.runs.map((run) => run.text).join('');
		expect(text).toBe('Style 1\u{1F601}');
	});

	it('is found again after another person changed it or the text before it', async () => {
		const { view, core, selected } = await openWordArt();
		const opened = selected();
		view.dispatch(view.state.tr.insertText('More. ', 1));
		expect(wordArtNow(view.state, opened, core.model)?.pos).toBe(opened.pos + 6);
		selected().apply(view, { text: 'Theirs', style: opened.style });
		const now = wordArtNow(view.state, opened, core.model)!;
		expect(now.text).toBe('Theirs');
		const { warp: _warp, ...flat } = opened.style;
		const style = { ...flat, outline: '00FF00' };
		// Their text and transform stay, and the outline chosen meanwhile is added.
		const merged = mergeWordArt(
			{ ...now, style: { ...now.style, shadow: '112233' } },
			{ ...opened, style: flat },
			{ text: opened.text, style },
		);
		expect(merged).toMatchObject({
			text: 'Theirs',
			style: { outline: '00FF00', shadow: '112233', warp: { preset: 'textWave1' } },
		});
		view.dispatch(view.state.tr.delete(now.pos, now.pos + 1));
		expect(wordArtNow(view.state, opened, core.model)).toBeUndefined();
	});

	it('says why its dialog does not open in a protected document', async () => {
		const { core, root } = await openWordArt(
			'<w:documentProtection w:edit="readOnly" w:enforcement="1"/>',
		);
		await core.inserts.openWordArt(true);
		const notice = await vi.waitFor(() => {
			const found = root.querySelector('.dve-protection-notice');
			if (!found) throw new Error('Nothing is said.');
			return found;
		});
		expect(notice.textContent).toBeTruthy();
		expect(root.querySelector('office-ui-dialog[open] textarea')).toBeNull();
	});

	it('opens its dialog on a double-click in Draft, where the second press keeps it selected', async () => {
		const { view, root, at } = await openWordArt();
		const target = view.nodeDOM(at) as HTMLElement;
		const press = new MouseEvent('mousedown', {
			...{ bubbles: true, cancelable: true, composed: true, detail: 2 },
		});
		target.dispatchEvent(press);
		expect(press.defaultPrevented).toBe(true);
		target.dispatchEvent(
			new MouseEvent('dblclick', { bubbles: true, cancelable: true, composed: true, detail: 2 }),
		);
		const dialog = await openDialog(root);
		expect(dialog.querySelector<HTMLInputElement>('input,textarea')!.value).toBe('Style 1');
		dialog.remove();
	});

	it('opens its dialog in an open header, and changes the header alone', async () => {
		const opened = await openPackage(
			await packageOf({
				body: '<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId9"/></w:sectPr>',
				bodyRels:
					'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
				parts: { 'word/header1.xml': `<w:hdr ${HEADER_NS}>${BOX}</w:hdr>` },
			}),
		);
		const { core, root } = opened;
		const story = openStory(opened, 'header');
		core.shell.printLayout!.element.append(story.dom);
		const [at] = opened.picturePositions(story);
		story.dispatch(story.state.tr.setSelection(NodeSelection.create(story.state.doc, at!)));
		const press = (type: string) => {
			const event = new MouseEvent(type, {
				...{ bubbles: true, cancelable: true, composed: true, detail: 2 },
			});
			story.nodeDOM(at!)!.dispatchEvent(event);
			return event;
		};
		expect(press('mousedown').defaultPrevented).toBe(true);
		press('dblclick');
		const dialog = await openDialog(root);
		dialog.querySelector<HTMLInputElement>('input,textarea')!.value = 'Header art';
		dialog
			.querySelector('office-ui-dialog-footer')!
			.dispatchEvent(
				new CustomEvent('office-dialog-footer-request', { detail: { id: 'confirm' } }),
			);
		await vi.waitFor(() =>
			expect(selectedWordArt(story.state, core.model)?.text).toBe('Header art'),
		);
		expect(core.view!.state.doc.textContent).toBe('Body');
	});
});
