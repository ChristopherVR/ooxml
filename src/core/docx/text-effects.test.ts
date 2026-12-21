import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx, type DocumentModel, type TextRun } from './index';
import { expectParagraph } from './test-support/access';
import { WORD_2010_NS } from './ligatures';
import { isEffectOff } from './text-effect-color';
import { WORD_NS } from './xml';

const W14 = `xmlns:w14="${WORD_2010_NS}"`;
async function open(rPr: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}" ${W14}><w:body><w:p><w:r><w:rPr>${rPr}</w:rPr><w:t>Effect</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
const firstRun = (model: DocumentModel) => expectParagraph(model.blocks[0]).runs[0]!;
async function xmlOf(bytes: Uint8Array) {
	return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}
const TOP = new Set([
	'w:rPr',
	'w:b',
	...['glow', 'shadow', 'reflection', 'textOutline', 'textFill', 'scene3d', 'props3d'].map(
		(name) => `w14:${name}`,
	),
	...['ligatures', 'numForm', 'numSpacing', 'stylisticSets', 'cntxtAlts'].map(
		(name) => `w14:${name}`,
	),
]);
/** The properties of the first `w:rPr`, not what is inside them. */
const names = (xml: string) =>
	[...(xml.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0].matchAll(/<(w14:\w+|w:\w+)[ />]/g) ?? [])]
		.map((m) => m[1]!)
		.filter((name) => TOP.has(name));

const FILE = `<w:b/><w14:textFill><w14:solidFill><w14:schemeClr w14:val="accent1"><w14:lumMod w14:val="75000"/></w14:schemeClr></w14:solidFill></w14:textFill>
<w14:textOutline w14:w="12700"><w14:solidFill><w14:srgbClr w14:val="ff0000"/></w14:solidFill></w14:textOutline>
<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="40000"/></w14:srgbClr></w14:shadow>
<w14:glow w14:rad="63500"><w14:schemeClr w14:val="accent1"><w14:alpha w14:val="40000"/></w14:schemeClr></w14:glow>
<w14:reflection w14:blurRad="6350" w14:stA="52000" w14:endA="300" w14:endPos="35000" w14:sy="-100000"/>
<w14:stylisticSets><w14:styleSet w14:id="2"/><w14:styleSet w14:id="7" w14:val="0"/></w14:stylisticSets>
<w14:cntxtAlts w14:val="0"/>`;

describe('text effects read from a file', () => {
	it('models every effect, its colour and its modifiers', async () => {
		const { model } = await open(FILE);
		expect(firstRun(model)).toMatchObject({
			textFill: { color: { scheme: 'accent1', lumMod: 75000 } },
			textOutline: { widthEmu: 12700, color: { srgb: 'ff0000' } },
			textShadow: {
				blurRad: 50800,
				dist: 38100,
				dir: 2700000,
				color: { srgb: '000000', alpha: 40000 },
			},
			textGlow: { rad: 63500, color: { scheme: 'accent1', alpha: 40000 } },
			textReflection: { blurRad: 6350, endPos: 35000, sy: -100000 },
			stylisticSets: [
				{ id: 2, on: true },
				{ id: 7, on: false },
			],
			contextualAlternates: false,
		});
	});

	it('marks a gradient or pattern as custom and bounds numbers and counts', async () => {
		const sets = Array.from({ length: 60 }, (_, i) => `<w14:styleSet w14:id="${i + 1}"/>`).join('');
		const { model } = await open(
			`<w14:textFill><w14:gradFill/></w14:textFill>
			<w14:textOutline w14:w="999999999999"><w14:gradFill/></w14:textOutline>
			<w14:shadow w14:blurRad="99999999999999" w14:dist="-5" w14:dir="999999999"/>
			<w14:glow w14:rad="NaN"/>
			<w14:reflection w14:sy="99999999999" w14:endPos="999999"/>
			<w14:stylisticSets>${sets}</w14:stylisticSets>`,
		);
		const run = firstRun(model);
		expect(run.textFill).toEqual({ custom: true });
		expect(run.textOutline).toEqual({ widthEmu: 20802600, custom: true });
		expect(run.textShadow).toMatchObject({ blurRad: 20802600, dist: 0, dir: 21600000 });
		expect(run.textGlow).toEqual({ rad: 0 });
		expect(run.textReflection).toMatchObject({ sy: 1000000, endPos: 100000 });
		expect(run.stylisticSets).toHaveLength(20);
	});
});

describe('text effects written to a file', () => {
	it('leaves out what is no colour modifier in a document a collaborator shared', async () => {
		const model = createDocument();
		const color = { scheme: 'accent1', lumMod: 75000, 'not a name<': 1, tint: 'x' } as never;
		model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'x', textFill: { color } }] }];
		const { model: saved } = await loadDocx(await saveDocx(model));
		expect(firstRun(saved).textFill).toEqual({ color: { scheme: 'accent1', lumMod: 75000 } });
	});

	it('writes a new run in the order Word writes, declares w14 as ignorable and reloads', async () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				runs: [
					{
						text: 'x',
						bold: true,
						numForm: 'oldStyle',
						ligatures: 'standard',
						contextualAlternates: true,
						stylisticSets: [{ id: 3, on: true }],
						textReflection: { blurRad: 6350, dist: 0, endPos: 35000, sy: -100000 },
						textFill: { color: { scheme: 'bg1' } },
						textOutline: { widthEmu: 9525, color: { scheme: 'accent1' } },
						textGlow: { rad: 101600, color: { scheme: 'accent1', alpha: 40000 } },
						textShadow: { blurRad: 50800, dist: 38100, dir: 2700000, color: { srgb: '000000' } },
					},
				],
			},
		];
		const xml = await xmlOf(await saveDocx(model));
		expect(names(xml)).toEqual([
			'w:rPr',
			'w:b',
			'w14:glow',
			'w14:shadow',
			'w14:reflection',
			'w14:textOutline',
			'w14:textFill',
			'w14:ligatures',
			'w14:numForm',
			'w14:stylisticSets',
			'w14:cntxtAlts',
		]);
		expect(xml).toMatch(/mc:Ignorable="[^"]*\bw14\b/);
		expect(xml).toContain(`xmlns:w14="${WORD_2010_NS}"`);
		const { model: reopened } = await loadDocx(await saveDocx(model));
		expect(firstRun(reopened)).toMatchObject({
			textGlow: { rad: 101600 },
			textShadow: { dist: 38100, color: { srgb: '000000' } },
			textOutline: { widthEmu: 9525 },
			textFill: { color: { scheme: 'bg1' } },
			stylisticSets: [{ id: 3, on: true }],
			contextualAlternates: true,
		});
	});

	it('replaces only the effect that changed and keeps every other w14 property as read', async () => {
		const { model, save } = await open(
			`<w14:shadow w14:blurRad="1" w14:dist="2" w14:dir="3"><w14:srgbClr w14:val="112233"><w14:satMod w14:val="175000"/></w14:srgbClr></w14:shadow>
			<w14:glow w14:rad="63500"><w14:srgbClr w14:val="445566"/></w14:glow>
			<w14:props3d w14:extrusionH="1"/><w14:scene3d><w14:camera w14:prst="orthographicFront"/><w14:lightRig w14:rig="threePt" w14:dir="t"/></w14:scene3d>`,
		);
		const run = firstRun(model);
		run.textGlow = { rad: 139700, color: { scheme: 'accent2' } };
		const xml = await xmlOf(await save(model));
		expect(xml).toContain('<w14:satMod w14:val="175000"/>');
		expect(xml).toContain('w14:rad="139700"');
		expect(xml).not.toContain('445566');
		expect(names(xml)).toEqual(['w:rPr', 'w14:glow', 'w14:shadow', 'w14:scene3d', 'w14:props3d']);
		const unchanged = await xmlOf(await save(model));
		expect(unchanged).toBe(xml);
	});

	it('removes an effect, and leaves a custom one it cannot model', async () => {
		const { model, save } = await open(
			`<w14:glow w14:rad="63500"/><w14:textFill><w14:gradFill/></w14:textFill>`,
		);
		delete firstRun(model).textGlow;
		const xml = await xmlOf(await save(model));
		expect(xml).not.toContain('w14:glow');
		expect(xml).toContain('<w14:gradFill/>');
	});

	it('writes every attribute Word writes: it draws nothing where the scale is missing', async () => {
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				runs: [
					{
						text: 'x',
						textShadow: {
							...{ blurRad: 0, dist: 38100, dir: 2700000 },
							color: { srgb: '000000', alpha: 60000 },
						},
						textReflection: { blurRad: 6350, dist: 0, endPos: 45500, sy: -100000 },
						textOutline: { widthEmu: 9525, color: { scheme: 'accent1' } },
					},
				],
			},
		];
		const xml = await xmlOf(await saveDocx(model));
		// As Word 16 saves the same effects.
		expect(xml).toContain(
			'<w14:shadow w14:blurRad="0" w14:dist="38100" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>',
		);
		expect(xml).toContain(
			'<w14:reflection w14:blurRad="6350" w14:stA="52000" w14:stPos="0" w14:endA="300" w14:endPos="45500" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>',
		);
		expect(xml).toContain(
			'<w14:textOutline w14:w="9525" w14:cap="rnd" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill><w14:schemeClr w14:val="accent1"/></w14:solidFill><w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>',
		);
	});

	it('keeps the dash, join, cap, compound and colour modifiers when the width changes', async () => {
		const { model, save } = await open(
			`<w14:textOutline w14:w="9525" w14:cap="sq" w14:cmpd="dbl" w14:algn="in"><w14:solidFill><w14:schemeClr w14:val="accent2"><w14:satMod w14:val="175000"/><w14:lumMod w14:val="75000"/><w14:alpha w14:val="60000"/></w14:schemeClr></w14:solidFill><w14:prstDash w14:val="sysDot"/><w14:miter w14:lim="800000"/></w14:textOutline>`,
		);
		const run = firstRun(model);
		run.textOutline = { ...run.textOutline!, widthEmu: 19050 };
		expect(await xmlOf(await save(model))).toContain(
			'<w14:textOutline w14:w="19050" w14:cap="sq" w14:cmpd="dbl" w14:algn="in"><w14:solidFill><w14:schemeClr w14:val="accent2"><w14:satMod w14:val="175000"/><w14:lumMod w14:val="75000"/><w14:alpha w14:val="60000"/></w14:schemeClr></w14:solidFill><w14:prstDash w14:val="sysDot"/><w14:miter w14:lim="800000"/></w14:textOutline>',
		);
	});

	it('changes the width of a gradient outline and keeps the gradient', async () => {
		const { model, save } = await open(
			`<w14:textOutline w14:w="9525"><w14:gradFill><w14:gsLst/></w14:gradFill></w14:textOutline>`,
		);
		const run = firstRun(model);
		run.textOutline = { ...run.textOutline!, widthEmu: 19050 };
		const xml = await xmlOf(await save(model));
		expect(xml).toContain('<w14:textOutline w14:w="19050"><w14:gradFill><w14:gsLst/>');
	});

	it('reads what Word writes for no effect as off, and writes the same', async () => {
		const off: Partial<TextRun> = {
			textShadow: { blurRad: 0, dist: 0, dir: 0, none: true, color: { srgb: '000000' } },
			textGlow: { rad: 0 },
			textReflection: { blurRad: 0, dist: 0, endPos: 0, sy: 0, none: true },
			textOutline: { widthEmu: 9525, none: true },
		};
		const model = createDocument();
		model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'x', ...off }] }];
		const bytes = await saveDocx(model);
		const run = firstRun((await loadDocx(bytes)).model);
		expect(run).toMatchObject(off);
		for (const effect of [run.textShadow, run.textGlow, run.textReflection, run.textOutline])
			expect(isEffectOff(effect)).toBe(true);
		const xml = await xmlOf(bytes);
		// As Word 16 saves an effect of a style that is turned off on the text.
		expect(xml).toContain(
			'<w14:shadow w14:blurRad="0" w14:dist="0" w14:dir="0" w14:sx="0" w14:sy="0" w14:kx="0" w14:ky="0" w14:algn="none"><w14:srgbClr w14:val="000000"/></w14:shadow>',
		);
		expect(xml).toContain(
			'<w14:reflection w14:blurRad="0" w14:stA="0" w14:stPos="0" w14:endA="0" w14:endPos="0" w14:dist="0" w14:dir="0" w14:fadeDir="0" w14:sx="0" w14:sy="0" w14:kx="0" w14:ky="0" w14:algn="none"/>',
		);
		expect(xml).toContain('<w14:noFill/>');
	});

	it('writes a visible effect anew over one that was off', async () => {
		const { model, save } = await open(
			'<w14:shadow w14:blurRad="0" w14:dist="0" w14:dir="0" w14:sx="0" w14:sy="0" w14:kx="0" w14:ky="0" w14:algn="none"><w14:srgbClr w14:val="000000"/></w14:shadow>',
		);
		firstRun(model).textShadow = { blurRad: 0, dist: 9, dir: 0, color: { srgb: '000000' } };
		expect(await xmlOf(await save(model))).toContain('w14:sx="100000"');
	});
});

describe('text effects a collaborator shared', () => {
	const save = async (effects: Record<string, unknown>) => {
		const model = createDocument();
		model.blocks = [
			{ type: 'paragraph', id: 'p', runs: [{ text: 'a', ...effects } as unknown as TextRun] },
		];
		return xmlOf(await saveDocx(model));
	};

	it.each([
		{ stylisticSets: 5 },
		{ stylisticSets: [null] },
		{ stylisticSets: [{ id: 'x', on: 1 }] },
		{ textFill: 5 },
		{ textFill: null },
		{ textFill: { color: { srgb: 'red' } } },
		{ textFill: { color: { srgb: 5 } } },
		{ textGlow: { rad: 'big' } },
		{ textShadow: [] },
		{ textOutline: { widthEmu: {} } },
		{ contextualAlternates: 'yes' },
	])('are left out where they are none: %j', async (effects) => {
		expect(await save(effects)).not.toContain('w14:');
	});

	it('keep what is valid beside what is not', async () => {
		const xml = await save({
			stylisticSets: [null, { id: 3, on: true }],
			textGlow: {
				rad: 12700,
				color: { srgb: '00FF00', tint: 'x', constructor: 5, toString: 5 },
				sides: 5,
			},
		});
		expect(xml).toContain('<w14:glow w14:rad="12700"><w14:srgbClr w14:val="00FF00"/></w14:glow>');
		expect(xml).toContain('<w14:stylisticSets><w14:styleSet w14:id="3" w14:val="1"/>');
	});
});

it('writes the effects before the record of a tracked formatting change, which is last', async () => {
	const { model } = await open(
		`<w:b/><w14:numForm w14:val="lining"/><w:rPrChange w:id="1" w:author="A"><w:rPr/></w:rPrChange>`,
	);
	const run = firstRun(model);
	run.textGlow = { rad: 12700, color: { srgb: '00ff00' } };
	run.ligatures = 'standard';
	const xml = await xmlOf(await saveDocx(model));
	const at = (name: string) => xml.indexOf(`<${name}`);
	expect(at('w:b/')).toBeGreaterThan(-1);
	expect(at('w14:glow')).toBeGreaterThan(at('w:b/'));
	expect(at('w14:ligatures')).toBeGreaterThan(at('w14:glow'));
	expect(at('w14:numForm')).toBeGreaterThan(at('w14:ligatures'));
	expect(at('w:rPrChange')).toBeGreaterThan(at('w14:numForm'));
});
