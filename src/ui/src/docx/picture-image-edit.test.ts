// @vitest-environment jsdom
// What Change Picture and Compress Pictures accept, what they refuse and say, and that a document
// they were used on can always be saved.
import { createCollabSession, createMemoryHub, transportProvider } from 'ooxml-core/collab';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { describe, expect, it, vi } from 'vitest';
import {
	compress,
	drawingXml,
	externalRel,
	imageRel,
	noisePng,
	openPackage,
	packageOf,
	paragraph,
	pictureRun,
	picturesIn,
	setUpEditors,
	storyParts,
	textRun,
	type DrawingXml,
} from './__fixtures__/picture-stories';

setUpEditors();
const CHANGED = /^word\/media\/dve-/;
const PROTECTED = 'Editing is restricted by document protection';
const IMAGE = 'word/media/image1.png';
const protection = (edit: string) => `<w:documentProtection w:edit="${edit}" w:enforcement="1"/>`;
const rels =
	imageRel('rId1', 'media/image1.png') + externalRel('rIdX', 'image', 'file:///c:/old.png');
const documentOf = (body: string, settings = '', parts: Record<string, string | Uint8Array> = {}) =>
	packageOf({
		body,
		bodyRels: rels,
		settings,
		parts: { [IMAGE]: noisePng(240, 120), ...parts },
	});
type Opened = Awaited<ReturnType<typeof openPackage>>;
const next = noisePng(240, 120, 9);
const bodyParts = ({ editor }: Opened) => storyParts(editor.documentModel!).body;
const notice = ({ root }: Opened) =>
	root.querySelector('.dve-protection-notice')?.textContent ?? undefined;
/** Runs the command although the ribbon may have disabled its button. */
async function openAnyway(opened: Opened, only = false, answer?: RegExp) {
	const button = opened.root.querySelector<HTMLButtonElement>('[aria-label="Compress Pictures"]')!;
	button.disabled = false;
	return compress(opened, { only }, answer);
}

describe('pictures with more behind them than an image', () => {
	const video =
		'<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><wp15:webVideoPr xmlns:wp15="http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing" embeddedHtml="&lt;iframe width=&quot;200&quot; height=&quot;113&quot; src=&quot;https://www.youtube.com/embed/abc&quot;&gt;&lt;/iframe&gt;" h="113" w="200"/></a:ext></a:extLst>';
	const kinds: [string, Partial<DrawingXml>, (xml: string, rels: string) => void][] = [
		[
			'an online video keeps its player',
			{ docPr: video },
			(xml) => expect(xml).toContain('youtube.com/embed/abc'),
		],
		[
			'a linked picture drops the link to the old file',
			{ blipAttributes: 'r:embed="rId1" r:link="rIdX"' },
			(xml, relationships) => {
				expect(xml).not.toContain('r:link');
				expect(relationships).not.toContain('old.png');
			},
		],
		[
			'the original of an SVG picture goes',
			{
				blip: `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdV"/></a:ext></a:extLst>`,
			},
			(xml, relationships) => {
				expect(xml).not.toContain('svgBlip');
				expect(relationships).not.toContain('image1.svg');
			},
		],
		[
			'the layers of artistic effects go',
			{
				blip: `<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rIdW"/></a14:imgProps></a:ext></a:extLst>`,
			},
			(xml, relationships) => {
				expect(xml).not.toContain('imgProps');
				expect(relationships).not.toContain('layer.wdp');
			},
		],
	];
	it.each(kinds)('%s', async (_name, spec, check) => {
		const bytes = await packageOf({
			body: paragraph(pictureRun({ id: 1, ...spec })),
			bodyRels:
				rels +
				imageRel('rIdV', 'media/image1.svg') +
				'<Relationship Id="rIdW" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="media/layer.wdp"/>',
			parts: {
				[IMAGE]: noisePng(240, 120),
				'word/media/image1.svg': '<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9"/>',
				'word/media/layer.wdp': 'layer',
			},
		});
		for (const how of ['change', 'compress'] as const) {
			const opened = await openPackage(bytes);
			opened.select(0);
			if (how === 'change') await opened.change(next);
			else if (/svgBlip/.test(spec.blip ?? '')) continue;
			else await compress(opened);
			expect(opened.errors).toEqual([]);
			const { zip, model } = await opened.save();
			expect(storyParts(model).body).toEqual([expect.stringMatching(CHANGED)]);
			check(
				await zip.file('word/document.xml')!.async('string'),
				await zip.file('word/_rels/document.xml.rels')!.async('string'),
			);
		}
	});

	it('the fallback of a picture for old readers does not keep showing the old image', async () => {
		const opened = await openPackage(
			await documentOf(
				paragraph(
					`<w:r><mc:AlternateContent><mc:Choice Requires="wps">${drawingXml({ id: 1 })}</mc:Choice><mc:Fallback><w:pict><v:shape id="s" style="width:72pt;height:36pt"><v:imagedata r:id="rId1"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`,
				),
			),
		);
		opened.select(0);
		await opened.change(next);
		const { zip } = await opened.save();
		expect(await zip.file('word/document.xml')!.async('string')).not.toMatch(/Fallback|imagedata/);
		expect(zip.file(IMAGE)).toBeNull();
	});

	it('legacy VML pictures and signature lines are refused, and the document saves', async () => {
		const shape = (inner: string) =>
			`<w:r><w:pict><v:shape id="s" type="#_x0000_t75" style="width:72pt;height:36pt"><v:imagedata r:id="rId1" cropleft="6554f"/>${inner}</v:shape></w:pict></w:r>`;
		const line =
			'<o:signatureline xmlns:o="urn:schemas-microsoft-com:office:office" v:ext="edit" id="{00000000-0000-0000-0000-000000000001}" provid="{00000000-0000-0000-0000-000000000000}" issignatureline="t"/>';
		for (const inner of ['', line]) {
			const opened = await openPackage(await documentOf(paragraph(shape(inner) + textRun('x'))));
			opened.select(0);
			await opened.change(next);
			const button = opened.root.querySelector<HTMLButtonElement>(
				'[aria-label="Compress Pictures"]',
			)!;
			expect(button.disabled).toBe(true);
			expect(bodyParts(opened)).toEqual([IMAGE]);
			await opened.save();
		}
	});

	it('picture bullets, charts and embedded objects keep their parts', async () => {
		const object =
			'<w:r><w:object w:dxaOrig="1440" w:dyaOrig="720"><v:shape id="o" style="width:72pt;height:36pt"><v:imagedata r:id="rId1"/></v:shape><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Excel.Sheet.12" ShapeID="o" DrawAspect="Content" ObjectID="_1" r:id="rIdO"/></w:object></w:r>';
		const numbering =
			'<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape style="width:9pt;height:9pt"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:numPicBullet></w:numbering>';
		const opened = await openPackage(
			await packageOf({
				body: paragraph(object) + paragraph(pictureRun({ id: 1 })),
				bodyRels:
					rels +
					'<Relationship Id="rIdO" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/a.xlsx"/><Relationship Id="rIdB" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
				parts: {
					[IMAGE]: noisePng(240, 120),
					'word/embeddings/a.xlsx': 'workbook',
					'word/numbering.xml': numbering,
					'word/_rels/numbering.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${imageRel('rId1', 'media/image1.png')}</Relationships>`,
				},
			}),
		);
		opened.select(1);
		const dialog = await compress(opened, { only: false });
		expect(dialog.textContent).toContain('Pictures compressed: 1.');
		const { zip } = await opened.save();
		expect(await zip.file(IMAGE)!.async('uint8array')).toEqual(noisePng(240, 120));
		expect(await zip.file('word/embeddings/a.xlsx')!.async('string')).toBe('workbook');
		expect(await zip.file('word/document.xml')!.async('string')).toContain(
			'<v:imagedata r:id="rId1"/>',
		);
	});
});

describe('where editing is not allowed', () => {
	it.each(['readOnly', 'comments', 'forms'])(
		'%s protection refuses both and says so',
		async (edit) => {
			const opened = await openPackage(
				await documentOf(paragraph(pictureRun({ id: 1 })), protection(edit)),
			);
			opened.select(0);
			await opened.change(next);
			await vi.waitFor(() => expect(notice(opened)).toBe(PROTECTED));
			expect(opened.core.inserts.pendingMedia.size).toBe(0);
			const dialog = await openAnyway(opened, false, /cannot be edited/);
			expect(dialog.textContent).toContain(`Pictures that cannot be edited: 1. ${PROTECTED}`);
			expect(dialog.textContent).toContain('Pictures that will be compressed: 0.');
			expect(bodyParts(opened)).toEqual([IMAGE]);
			expect((await opened.save()).bytes).toEqual(await opened.editor.saveBytes());
		},
	);

	it('changes the pictures in the ranges the user may edit, and counts the others', async () => {
		const opened = await openPackage(
			await documentOf(
				paragraph(pictureRun({ id: 1 })) +
					paragraph(
						`<w:permStart w:id="1" w:edGrp="everyone"/>${pictureRun({ id: 2 })}<w:permEnd w:id="1"/>`,
					),
				protection('readOnly'),
			),
		);
		opened.select(1);
		const dialog = await openAnyway(opened);
		expect(dialog.textContent).toContain('Pictures compressed: 1. Skipped: 1.');
		expect(dialog.textContent).toContain(`Pictures that cannot be edited: 1. ${PROTECTED}`);
		const [kept, changed] = bodyParts(opened);
		expect([kept, changed]).toEqual([IMAGE, expect.stringMatching(CHANGED)]);
		opened.select(1);
		await opened.change(next);
		expect(bodyParts(opened)[1]).not.toBe(changed);
		await opened.save();
	});

	it.each([
		[
			'inline',
			(run: string, lock: string) =>
				paragraph(`<w:sdt>${lock}<w:sdtContent>${run}</w:sdtContent></w:sdt>`),
		],
		[
			'block',
			(run: string, lock: string) =>
				`<w:sdt>${lock}<w:sdtContent>${paragraph(run)}</w:sdtContent></w:sdt>`,
		],
	])('an %s content-locked control refuses both', async (_level, wrap) => {
		const lock = '<w:sdtPr><w:id w:val="5"/><w:lock w:val="contentLocked"/></w:sdtPr>';
		const opened = await openPackage(
			await documentOf(wrap(pictureRun({ id: 1 }), lock) + paragraph(pictureRun({ id: 2 }))),
		);
		for (const loose of [false, true]) {
			opened.editor.contentLockAllowsFormatting = loose;
			opened.select(0);
			await opened.change(next);
			await vi.waitFor(() => expect(notice(opened) ?? '').toContain('Contents cannot be edited'));
		}
		const dialog = await compress(opened, { only: false });
		expect(dialog.textContent).toContain('Pictures compressed: 1. Skipped: 1.');
		expect(dialog.textContent).toContain('Contents cannot be edited');
		expect(bodyParts(opened)).toEqual([IMAGE, expect.stringMatching(CHANGED)]);
	});

	it('works under formatting protection and forced tracked changes', async () => {
		for (const settings of [
			'<w:documentProtection w:formatting="1" w:enforcement="1"/>',
			protection('trackedChanges'),
		]) {
			const opened = await openPackage(
				await documentOf(paragraph(pictureRun({ id: 1 })), settings),
			);
			opened.select(0);
			await opened.change(next);
			expect(bodyParts(opened).at(-1)).toMatch(CHANGED);
			expect(notice(opened)).toBeUndefined();
			await opened.save();
		}
	});
});

describe('what a run of Compress Pictures counts', () => {
	it('one of two places that hold the very same picture', async () => {
		const opened = await openPackage(await documentOf(paragraph(pictureRun({ id: 1 }))));
		const { view, picturePositions, select } = opened;
		const [pos] = picturePositions();
		view.dispatch(view.state.tr.insert(pos! + 1, view.state.doc.nodeAt(pos!)!));
		select(1);
		const dialog = await compress(opened, { only: true });
		expect(dialog.textContent).toContain('Pictures compressed: 1. Skipped: 0. Saved: 0 KB.');
		expect(bodyParts(opened)).toEqual([IMAGE, expect.stringMatching(CHANGED)]);
		await opened.save();
	});

	it('a picture that is still there after edits on both sides, and none that was deleted', async () => {
		const opened = await openPackage(
			await documentOf(
				paragraph(textRun('a') + pictureRun({ id: 1 }) + textRun('b')) +
					paragraph(pictureRun({ id: 2 })),
			),
		);
		const { view, select, core, picturePositions } = opened;
		select(0);
		const bytes = vi.spyOn(core.inserts as never as { media(): unknown }, 'media');
		const { compressPictures, pictureTargets } = await import('./picture-compress');
		const media = (name: string) => core.loaded?.media?.get(name);
		const host = {
			view: () => view,
			media,
			newMediaPartName: () => 'word/media/dve-1.png',
			stageMedia: () => {},
			pendingMedia: core.inserts.pendingMedia,
		};
		const running = compressPictures(host, view, pictureTargets(view, false), {
			ppi: 96,
			onlyThisPicture: false,
			deleteCroppedAreas: true,
		});
		view.dispatch(view.state.tr.insertText('before', 1));
		const last = picturePositions()[1]!;
		view.dispatch(view.state.tr.delete(last, last + 1));
		view.dispatch(view.state.tr.insertText('after', view.state.doc.content.size - 1));
		expect(await running).toMatchObject({ compressed: 1, skipped: 1, refused: 0 });
		expect(bodyParts(opened)).toEqual([expect.stringMatching(CHANGED)]);
		bytes.mockRestore();
	});
});

describe('in a collaboration room', () => {
	const mediaOf = ({ core }: Opened) => wordYjsPluginKey.getState(core.view!.state)!.media;
	async function room() {
		const bytes = await packageOf({
			body: paragraph(pictureRun({ id: 1 })) + paragraph(pictureRun({ id: 2, rel: 'rId2' })),
			bodyRels: rels + imageRel('rId2', 'media/image2.png'),
			parts: { [IMAGE]: noisePng(240, 120), 'word/media/image2.png': noisePng(240, 120, 3) },
		});
		const hub = createMemoryHub();
		const peers: (Opened & {
			view: NonNullable<Opened['core']['view']>;
			media(): ReturnType<typeof mediaOf>;
		})[] = [];
		const sessions = ['Ada', 'Grace'].map((name) =>
			createCollabSession({
				roomId: 'pictures',
				provider: transportProvider({ transport: hub.createTransport('pictures') }),
				user: { name },
				heartbeatMs: 0,
				teardown: false,
			}),
		);
		for (const session of sessions) {
			const opened = await openPackage(bytes);
			opened.editor.startYjsCollaboration(session, {
				documentId: 'pictures',
				initializeIfEmpty: !peers.length,
			});
			peers.push({
				...opened,
				view: opened.core.view!,
				media: () => mediaOf(opened),
			});
		}
		const close = () => {
			for (const { editor } of peers) editor.stopCollaboration(true);
		};
		return { ada: peers[0]!, grace: peers[1]!, close };
	}

	it('the other editor saves the changed picture into its own drawing, after undo too', async () => {
		const { ada, grace, close } = await room();
		ada.select(0, ada.view);
		await ada.change(next);
		expect(ada.errors).toEqual([]);
		const saved = await grace.save();
		const [changed, other] = storyParts(saved.model).body;
		expect(other).toBe('word/media/image2.png');
		expect(await saved.zip.file(changed!)!.async('uint8array')).toEqual(next);
		expect(await saved.zip.file('word/document.xml')!.async('string')).toContain('name="source 1"');
		wordYjsPluginKey.getState(ada.view.state)!.undo();
		for (const peer of [ada, grace])
			expect(storyParts((await peer.save()).model).body).toEqual([IMAGE, 'word/media/image2.png']);
		close();
	});

	it('a run that stops, or that the room refuses in the middle, leaves nothing half done', async () => {
		const { ada, close } = await room();
		ada.select(0, ada.view);
		const media = ada.media();
		const before = media.all().size;
		const publish = media.publish.bind(media);
		let calls = 0;
		vi.spyOn(media, 'publish').mockImplementation((name, part) => {
			if (calls++) throw new Error('The room is full.');
			publish(name, part);
		});
		const dialog = await compress(ada, { only: false });
		expect(dialog.textContent).toContain('Pictures compressed: 1. Skipped: 1.');
		expect(dialog.textContent).toContain('The room is full.');
		expect(media.all().size).toBe(before + 1);
		await ada.save();
		vi.restoreAllMocks();
		const { compressPictures, pictureTargets } = await import('./picture-compress');
		const aborted = new AbortController();
		const running = compressPictures(
			{
				view: () => ada.view,
				media: (name) => ada.core.loaded?.media?.get(name),
				newMediaPartName: (type) => media.partName(type),
				stageMedia: (name, part) => media.publish(name, part),
				pendingMedia: new Map(),
			},
			ada.view,
			pictureTargets(ada.view, false),
			{ ppi: 96, onlyThisPicture: false, deleteCroppedAreas: true },
			aborted.signal,
		);
		aborted.abort();
		expect(await running).toMatchObject({ aborted: true });
		expect(media.all().size).toBe(before + 1);
		close();
	});
});

it('deletes a crop of 99 % and more at the resolution that was asked for', async () => {
	const opened = await openPackage(
		await documentOf(
			paragraph(pictureRun({ id: 1, fill: '<a:srcRect l="99500"/>', cx: 9525, cy: 914400 })),
		),
	);
	opened.select(0);
	const dialog = await compress(opened, { crop: true });
	expect(dialog.textContent).toContain('Pictures compressed: 1.');
	expect(picturesIn(opened.editor.documentModel!.blocks)[0]!.pictureFill?.crop).toBeUndefined();
});
