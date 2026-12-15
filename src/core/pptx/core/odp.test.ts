import { afterEach, expect, it } from 'vitest';
import JSZip from 'jszip';
import { ODF } from '../../xml/odf';
import { buildBasicPresentation } from '../../vba/test-support/basic-presentation';
import { listOpenDocumentBasicModules } from '../../vba/run/basic-project';
import { PptxHandler } from './PptxHandler';

const handlers: PptxHandler[] = [];
function create() {
	const handler = new PptxHandler();
	handlers.push(handler);
	return handler;
}
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
});

it('imports named text frames only and saves a separate PowerPoint copy without scripts', async () => {
	const handler = create();
	const bytes = await buildBasicPresentation();
	const loaded = await handler.load(new Uint8Array(bytes).buffer);
	expect(loaded.slides.map((s) => s.name)).toEqual(['Intro', 'Summary']);
	expect(loaded.slides[0]!.elements).toMatchObject([
		{ name: 'Title', x: 96, y: 96, width: 576, height: 96, text: 'Hello' },
		{ name: 'Subtitle', text: 'First line\nSecond line' },
	]);
	expect(loaded.warnings).toContainEqual(expect.objectContaining({ code: 'ODP_TEXT_ONLY_IMPORT' }));
	expect(handler.requiresPresentationCopy()).toBe(true);
	expect(handler.getCompatibilityWarnings()).toContainEqual(
		expect.objectContaining({ code: 'ODP_TEXT_ONLY_IMPORT' }),
	);
	expect(JSON.stringify(loaded)).not.toContain('Greet');
	handler.getBasicSource()!.fill(0);
	expect(await listOpenDocumentBasicModules(handler.getBasicSource()!, 'presentation')).toEqual([
		{ library: 'Standard', name: 'Entry' },
		{ library: 'Reports', name: 'Helpers' },
	]);
	const saved = await handler.save(loaded.slides);
	const zip = await JSZip.loadAsync(saved);
	expect(zip.file('ppt/vbaProject.bin')).toBeNull();
	expect(zip.file(/^Basic\//)).toEqual([]);
	expect(handler.requiresPresentationCopy()).toBe(true);
	const reopened = await handler.load(new Uint8Array(saved).buffer);
	expect(handler.requiresPresentationCopy()).toBe(false);
	expect(handler.getBasicSource()).toBeUndefined();
	expect(reopened.slides.map((s) => s.name)).toEqual(['Intro', 'Summary']);
	expect(reopened.slides[0]!.elements).toMatchObject([
		{ name: 'Title', text: 'Hello' },
		{ name: 'Subtitle', text: 'First line\nSecond line' },
	]);
});

// Minimal script-free layout based on new Impress title slides saved through
// the LibreOffice 26.8 UNO API. An unused text placeholder is still a shape.
function titleLayout(attributes: string, body: string, extra = '') {
	const zip = new JSZip();
	zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
	zip.file(
		'content.xml',
		`<office:document-content xmlns:office="${ODF.office}" xmlns:draw="${ODF.draw}" xmlns:presentation="${ODF.presentation}" xmlns:svg="${ODF.svg}" xmlns:text="${ODF.text}">
		<office:body><office:presentation><draw:page draw:name="page1">
		<draw:frame presentation:class="title" presentation:placeholder="true" svg:width="25.199cm" svg:height="2.629cm" svg:x="1.4cm" svg:y="0.628cm"><draw:text-box/></draw:frame>
		<draw:frame ${attributes} svg:width="25.199cm" svg:height="9.134cm" svg:x="1.4cm" svg:y="3.685cm"><draw:text-box>${body}</draw:text-box></draw:frame>
		${extra}
		<presentation:notes><draw:page-thumbnail/></presentation:notes>
		</draw:page></office:presentation></office:body></office:document-content>`,
	);
	return zip.generateAsync({ type: 'arraybuffer' });
}

it.each([
	['presentation:class="subtitle" presentation:placeholder="true"', '', ''],
	['presentation:class="subtitle"', '<text:p>Avery Lee</text:p>', 'Avery Lee'],
	['presentation:class="outline" presentation:placeholder="true"', '', ''],
	['presentation:class="outline"', '<text:p>One</text:p><text:p>Two</text:p>', 'One\nTwo'],
])('keeps empty and filled text frames in index order for %s', async (attributes, body, second) => {
	const handler = create();
	const source = await titleLayout(attributes, body);
	const result = await handler.load(source);
	expect(handler.getBasicSource()).toBeUndefined();
	expect(handler.requiresPresentationCopy()).toBe(true);
	const frames = [
		{ name: 'Text 1', text: '' },
		{ name: 'Text 2', text: second },
	];
	expect(result.slides[0]!.elements).toMatchObject(
		frames.map((frame) => ({ ...frame, type: 'text' })),
	);
	const copy = await handler.save(result.slides);
	const reopened = await handler.load(new Uint8Array(copy).buffer);
	// The PPTX parser classifies empty frames as shapes. Their names,
	// positions in the shape collection and text must still agree.
	expect(reopened.slides[0]!.elements).toMatchObject(frames);
	await expect(create().load(source, { limits: { maxShapes: 1 } })).rejects.toMatchObject({
		limit: 'maxShapes',
	});
});

it.each([
	['presentation:class="graphic" presentation:placeholder="true"', '', ''],
	['presentation:placeholder="true"', '', ''],
	['presentation:class="subtitle" presentation:placeholder="true"', '<text:p>Prompt</text:p>', ''],
	['presentation:class="outline" presentation:placeholder="maybe"', '', ''],
	['presentation:class="subtitle"', '', '<draw:rect><text:p/></draw:rect>'],
])(
	'rejects ambiguous placeholders and non-text drawings %s %s %s',
	async (attributes, body, extra) => {
		await expect(create().load(await titleLayout(attributes, body, extra))).rejects.toThrow(
			/simple/,
		);
	},
);

it('never offers modules from a signed deck', async () => {
	const handler = create();
	const zip = await JSZip.loadAsync(await buildBasicPresentation());
	zip.file('META-INF/macrosignatures.xml', 'signed');
	const loaded = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
	expect(loaded.slides.length).toBe(2);
	expect(handler.getBasicSource()).toBeUndefined();
	expect(handler.requiresPresentationCopy()).toBe(true);
});

it.each(['maxSlides', 'maxShapes', 'maxInputBytes', 'maxUncompressedBytes', 'maxEntries'] as const)(
	'honors %s on the original source',
	async (limit) => {
		const input = await buildBasicPresentation();
		await expect(
			create().load(new Uint8Array(input).buffer, { limits: { [limit]: 1 } }),
		).rejects.toMatchObject(
			limit === 'maxEntries' || limit === 'maxUncompressedBytes' ? { loadLimit: limit } : { limit },
		);
	},
);

it.each([
	['<draw:text-box>', '<draw:text-box>Unsupported direct text'],
	[
		'<draw:page ',
		'<draw:page xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="file:///outside" ',
	],
	['draw:name="Subtitle"', 'draw:name="Subtitle" draw:z-index="0"'],
	['<draw:text-box>', '<draw:image/><draw:text-box>'],
	['<draw:frame ', '<draw:frame draw:transform="rotate(1)" '],
	[
		'<draw:frame ',
		'<draw:frame xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="https://example.invalid/" ',
	],
	['<text:s/>', '<text:s text:c="999999999"/>'],
	['draw:name="Summary"', 'draw:name="intro"'],
	['draw:name="Subtitle"', 'draw:name="title"'],
	['svg:width="6in"', 'svg:width="0in"'],
	['<draw:page ', '<draw:g/><draw:page '],
])('refuses unsupported or ambiguous content %s to %s', async (before, after) => {
	const zip = await JSZip.loadAsync(await buildBasicPresentation());
	const body = await zip.file('content.xml')!.async('string');
	zip.file('content.xml', body.replace(before, after));
	const handler = create();
	await expect(handler.load(await zip.generateAsync({ type: 'arraybuffer' }))).rejects.toThrow(
		/simple/,
	);
	expect(handler.getBasicSource()).toBeUndefined();
});
