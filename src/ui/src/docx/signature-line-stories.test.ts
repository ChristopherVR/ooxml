// @vitest-environment jsdom
// Sign on a signature line that stands in a header or footer, as on one in the body.
import {
	createDocument,
	loadDocx,
	saveDocx,
	signatureLineImage,
	type Block,
	type SignatureLineSpec,
} from 'ooxml-core/docx';
import { describe, expect, it, vi } from 'vitest';
import { noisePng, openPackage, setUpEditors } from './__fixtures__/picture-stories';
import { openSignDialog } from './signature-signing';

setUpEditors();

const MEDIA = { partName: 'word/media/line.png', contentType: 'image/png' };
const LINE: SignatureLineSpec = {
	id: '{11111111-0000-0000-0000-000000000000}',
	suggestedSigner: 'Header Signer',
	allowComments: true,
	showSignDate: true,
};
const SIGNER = { certificate: () => new Uint8Array(1), sign: async () => new Uint8Array(1) };

/** A document with an empty body and a signature line in its header or its footer. */
async function withLine(kind: 'headers' | 'footers') {
	const loaded = await loadDocx(await saveDocx(createDocument()));
	const model = structuredClone(loaded.model);
	const blocks: Block[] = [
		{ type: 'paragraph', id: 's1', runs: [{ text: '', image: signatureLineImage(LINE, MEDIA) }] },
	];
	const partName = `word/${kind.slice(0, -1)}1.xml`;
	model.sections![0]![kind] = { default: { partName, blocks } };
	const media = new Map([
		[MEDIA.partName, { bytes: noisePng(8, 4), contentType: MEDIA.contentType }],
	]);
	const opened = await openPackage(await loaded.save(model, media));
	opened.core.documentSigner = SIGNER;
	return opened;
}

const signDialog = (root: ShadowRoot) =>
	vi.waitFor(() => {
		const dialog = root.querySelector<HTMLElement>('.dve-sign-dialog');
		if (!dialog) throw new Error('not open');
		return dialog;
	});

describe('signing a line in a header or footer', () => {
	it.each(['headers', 'footers'] as const)(
		'is offered by Sign when the body has no line (%s)',
		async (kind) => {
			const { core, root } = await withLine(kind);
			await openSignDialog(core);
			expect((await signDialog(root)).textContent).toContain('Header Signer');
		},
	);

	it('opens from a double-click on the line, as in the body', async () => {
		const { core, root, picturePositions } = await withLine('headers');
		const container = document.createElement('div');
		document.body.append(container);
		core.parts.editOnPage({
			container,
			kind: 'headers',
			slot: 'default',
			sectionIndex: 0,
			blocks: core.model.sections![0]!.headers!.default!.blocks,
			closed: () => {},
		});
		const story = core.parts.activeView()!;
		const picture = story.nodeDOM(picturePositions(story)[0]!) as HTMLElement;
		picture.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		expect((await signDialog(root)).textContent).toContain('Header Signer');
	});
});
