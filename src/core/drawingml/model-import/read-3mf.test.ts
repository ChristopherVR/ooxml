import { expect, it } from 'vitest';
import { encodePng } from '../raster-encode';
import { convert, CORE, MATERIALS, threeMf, TRIANGLE_MESH } from './test-support/test-models';

const model = (resources: string, build: string, attributes = '') =>
	`<?xml version="1.0"?><model unit="millimeter" ${CORE} ${MATERIALS} ${attributes}><resources>${resources}</resources><build>${build}</build></model>`;
const object = (id: number, content = TRIANGLE_MESH(), attributes = '') =>
	`<object id="${id}" ${attributes}>${content}</object>`;

it('takes millimetres with z up to metres with y up, centred', async () => {
	const { primitives, metersPerModelUnit, losses } = await convert(
		await threeMf(model(object(1), '<item objectid="1"/>')),
	);
	const [primitive] = primitives;
	const rounded = primitive!.corners['POSITION']!.map((point) => point.map((n) => +n.toFixed(6)));
	expect(rounded).toEqual([
		[-0.005, 0, 0.005],
		[0.005, 0, 0.005],
		[-0.005, 0, -0.005],
	]);
	expect(primitive!.corners['NORMAL']).toEqual([
		[0, 1, 0],
		[0, 1, 0],
		[0, 1, 0],
	]);
	expect(metersPerModelUnit).toBeCloseTo(100, 3);
	expect(losses).toEqual({ materials: false, geometry: false });
});

it('places components inside components and turns the winding of a mirrored one', async () => {
	const { primitives } = await convert(
		await threeMf(
			model(
				object(1) +
					object(
						2,
						'<components><component objectid="1" transform="2 0 0 0 1 0 0 0 1 0 0 0"/></components>',
					) +
					object(
						3,
						'<components><component objectid="2"/><component objectid="1" transform="-1 0 0 0 1 0 0 0 1 0 0 0"/></components>',
					),
				'<item objectid="3" transform="1 0 0 0 1 0 0 0 1 5 0 0"/>',
			),
		),
	);
	const points = primitives[0]!.corners['POSITION']!;
	const xs = points.map(([x]) => x!);
	expect(points).toHaveLength(6);
	// 20 mm to the right and 10 mm to the left of the same edge.
	expect(Math.max(...xs) - Math.min(...xs)).toBeCloseTo(0.03, 6);
	for (const normal of primitives[0]!.corners['NORMAL']!) expect(normal).toEqual([0, 1, 0]);
});

it('reads base materials, colour groups and textures', async () => {
	const png = encodePng(1, 1, Uint8Array.of(255, 0, 0));
	const { primitives, json, image, losses } = await convert(
		await threeMf(
			model(
				'<basematerials id="5"><base name="Skin" displaycolor="#FF0000"/><base name="Glass" displaycolor="#FFFFFF80"/></basematerials>' +
					'<m:colorgroup id="6"><m:color color="#00FF00"/><m:color color="#0000FF"/></m:colorgroup>' +
					'<m:texture2d id="7" path="/3D/Textures/a.png" contenttype="image/png" tilestyleu="mirror" tilestylev="clamp"/>' +
					'<m:texture2dgroup id="8" texid="7"><m:tex2coord u="0" v="0"/><m:tex2coord u="1" v="0"/><m:tex2coord u="0" v="1"/></m:texture2dgroup>' +
					object(1, TRIANGLE_MESH(), 'pid="5" pindex="1"') +
					object(2, TRIANGLE_MESH('pid="6" p1="0" p2="1" p3="1"')) +
					object(3, TRIANGLE_MESH('pid="8" p1="0" p2="1" p3="2"')),
				'<item objectid="1"/><item objectid="2"/><item objectid="3"/>',
			),
			{ '3D/Textures/a.png': png },
		),
	);
	const [glass, colored, textured] = primitives;
	expect(glass!.material).toMatchObject({ name: 'Glass', alphaMode: 'BLEND' });
	expect(glass!.material.pbrMetallicRoughness.baseColorFactor[3]).toBeCloseTo(128 / 255);
	expect(colored!.corners['COLOR_0']).toEqual([
		[0, 65535, 0, 65535],
		[0, 0, 65535, 65535],
		[0, 0, 65535, 65535],
	]);
	expect(textured!.corners['TEXCOORD_0']).toEqual([
		[0, 1],
		[1, 1],
		[0, 0],
	]);
	expect(json.samplers).toMatchObject([{ wrapS: 33648, wrapT: 33071 }]);
	expect(image(0)).toEqual(png);
	expect(losses.materials).toBe(false);
});

it('follows the production extension to another part of the package', async () => {
	const { primitives } = await convert(
		await threeMf(
			model(
				object(
					2,
					'<components><component objectid="1" p:path="/3D/Objects/a.model"/></components>',
				),
				'<item objectid="2"/>',
				'xmlns:p="http://schemas.microsoft.com/3dmanufacturing/production/2015/06" requiredextensions="p"',
			),
			{ '3D/Objects/a.model': model(object(1), '') },
		),
	);
	expect(primitives[0]!.corners['POSITION']).toHaveLength(3);
});

it('says what it leaves out', async () => {
	const { losses, primitives } = await convert(
		await threeMf(
			model(
				'<m:compositematerials id="5" matid="4" matindices="0 1"/>' +
					'<m:texture2d id="7" path="/3D/missing.png" contenttype="image/png"/>' +
					object(1, TRIANGLE_MESH('pid="5" p1="0"')) +
					object(2, TRIANGLE_MESH(), 'type="other"'),
				'<item objectid="1"/><item objectid="2"/>',
			),
		),
	);
	expect(losses).toEqual({ materials: true, geometry: true });
	expect(primitives).toHaveLength(1);
});

it('refuses packages that are damaged, or that multiply without end', async () => {
	const failure = async (xml: string) =>
		convert(await threeMf(xml)).then(
			() => undefined,
			(error: { code?: string }) => error.code,
		);
	const component = (id: number) =>
		`<components>${`<component objectid="${id}"/>`.repeat(10)}</components>`;
	const doubling = [object(1, '')];
	for (let id = 2; id < 12; id++) doubling.push(object(id, component(id - 1)));
	expect(await failure(model(doubling.join(''), '<item objectid="11"/>'))).toBe('too-large');
	const loop = object(1, '<components><component objectid="1"/></components>');
	expect(await failure(model(loop, '<item objectid="1"/>'))).toBe('too-large');
	expect(await failure(model(object(1), '<item objectid="9"/>'))).toBe('damaged');
	expect(await failure(model(object(1), ''))).toBe('empty');
	expect(await failure(`<!DOCTYPE model>${model(object(1), '<item objectid="1"/>')}`)).toBe(
		'damaged',
	);
	expect(await failure(model(object(1), '<item objectid="1"/>').replace('x="10"', 'x="NaN"'))).toBe(
		'damaged',
	);
	expect(await failure(model(object(1), '<item objectid="1"/>').replace('v3="2"', 'v3="3"'))).toBe(
		'damaged',
	);
	expect(
		await failure(
			model(object(1), '<item objectid="1"/>', 'xmlns:s="urn:other" requiredextensions="s"'),
		),
	).toBe('unsupported');
	expect(await failure('<model')).toBe('damaged');
});

it('stores a picture once for all the textures that name it', async () => {
	const textures = Array.from(
		{ length: 3 },
		(_, i) =>
			`<m:texture2d id="${i + 10}" path="/3D/a.png" contenttype="image/png"/>` +
			`<m:texture2dgroup id="${i + 20}" texid="${i + 10}"><m:tex2coord u="0" v="0"/></m:texture2dgroup>` +
			object(i + 1, TRIANGLE_MESH(`pid="${i + 20}" p1="0"`)),
	);
	const items = [1, 2, 3].map((id) => `<item objectid="${id}"/>`).join('');
	const { json } = await convert(
		await threeMf(model(textures.join(''), items), {
			'3D/a.png': encodePng(1, 1, Uint8Array.of(255, 0, 0)),
		}),
	);
	expect(json.textures).toHaveLength(3);
	expect(json.images).toHaveLength(1);
});

it('bounds how many objects, components, items and property groups a part declares', async () => {
	const many = 120_000;
	const ids = (tag: (id: number) => string) =>
		Array.from({ length: many }, (_, i) => tag(i + 2)).join('');
	const item = '<item objectid="1"/>';
	for (const xml of [
		model(object(1) + ids((id) => `<object id="${id}"><mesh/></object>`), item),
		model(object(1) + ids((id) => `<m:colorgroup id="${id}"/>`), item),
		model(
			object(1) + object(2, `<components>${'<component objectid="1"/>'.repeat(many)}</components>`),
			item,
		),
		model(object(1), item.repeat(many)),
	])
		await expect(convert(await threeMf(xml))).rejects.toMatchObject({ code: 'too-large' });
}, 60_000);
