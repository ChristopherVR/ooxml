// Names read from a diagram part (layout definition, data model, colours part,
// theme) used as keys into plain tables must not reach `Object.prototype` members. Each case drives
// the real code with `constructor`, `__proto__` and `toString` and expects what an unknown name gives.
import { describe, expect, it } from 'vitest';
import { BUILTIN_SMARTART_COLORS_XML, BUILTIN_SMARTART_QUICK_STYLE_XML } from './builtin';
import { builtinLayoutIdForPreset, loadBuiltinSmartArtLayoutXml } from './builtin';
import { parseDiagramDataModel } from './data-model';
import { evaluateCondition } from './engine/conditions';
import { applyConstraint, valueOf } from './engine/constraint-eval';
import type { DataPoint } from './engine/data-points';
import type { EngineNode } from './engine/engine-node';
import type { LdCondition, LdConstraint } from './engine/layout-def-types';
import { parseOrderedXml } from './engine/ordered-xml';
import { DEFAULT_REGISTRY } from './engine/registry';
import { diagramLayoutData } from './layout-preview';
import { resolveDiagramLayoutCategory } from './layout-category';
import { resolveFontTable } from './layout/smartart-font-table';
import { discoverArrangement } from './layout/smartart-layout-interpreter-model';
import { evaluateVar } from './layout/smartart-layout-interpreter-when-var';
import { captureDiagramPictures } from './picture-layout';
import { parseThemeFormatScheme } from '../drawingml/format-scheme';
import { parseXml } from '../xml/index';
import { buildGeneratedDiagramCache } from './write/cache';
import { writeInsertedDiagramData } from './write/inserted';

const NAMES = ['constructor', '__proto__', 'toString'];
const UNKNOWN = 'notAName';
const NS_DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function engineNode(): EngineNode {
	return {
		name: 'n',
		point: { id: 'p', type: 'node', children: [] } satisfies DataPoint,
		alg: { type: 'composite', params: {} },
		presOf: [],
		hasPresOf: false,
		presOfAnchored: false,
		constraints: [],
		rules: [],
		vars: {},
		children: [],
		order: 0,
		values: new Map(),
		minValues: new Map(),
		maxValues: new Map(),
		deferred: [],
		groups: [],
		rotation: 0,
	};
}

describe('diagram engine and layout interpreter names', () => {
	it('conditions.ts:115 var condition arg', () => {
		const point: DataPoint = { id: 'p', type: 'node', children: [] };
		for (const name of NAMES) {
			const condition = (op: string): LdCondition => ({
				func: 'var',
				arg: name,
				op,
				val: 'x',
				axis: [],
				ptType: [],
				hideLastTrans: [],
				st: [],
				cnt: [],
				step: [],
			});
			for (const op of ['equ', 'neq']) {
				const unknown = { ...condition(op), arg: UNKNOWN };
				expect(evaluateCondition(condition(op), point, () => undefined)).toBe(
					evaluateCondition(unknown, point, () => undefined),
				);
			}
		}
	});

	it('constraint-eval.ts:143 constraint refType', () => {
		for (const name of NAMES) {
			expect(valueOf(engineNode(), name)).toBe(valueOf(engineNode(), UNKNOWN));
			const run = (refType: string) => {
				const node = engineNode();
				const constraint: LdConstraint = {
					type: 'w',
					for: 'self',
					ptType: 'all',
					refType,
					refFor: 'self',
					refPtType: 'all',
					op: 'none',
					val: 0,
					hasVal: false,
					fact: 1,
				};
				applyConstraint(node, constraint);
				return [...node.values.entries()];
			};
			expect(run(name)).toStrictEqual(run(UNKNOWN));
		}
	});

	it('ordered-xml.ts:38 entity name inside an attribute value', () => {
		for (const name of NAMES) {
			// An entity that is not one of the five predefined ones is left as written.
			expect(parseOrderedXml(`<r a="x &${name}; y"/>`)?.attrs.a).toBe(`x &${name}; y`);
		}
	});

	it('registry.ts:36 and :39 alg type', () => {
		const composite = DEFAULT_REGISTRY.resolve(UNKNOWN);
		for (const name of NAMES) {
			expect(DEFAULT_REGISTRY.resolve(name)).toBe(composite);
			expect(DEFAULT_REGISTRY.resolvePost?.(name)).toBeUndefined();
		}
	});

	it('layout-category.ts:40 category type', () => {
		for (const name of NAMES) {
			expect(resolveDiagramLayoutCategory('some/process/id', [name])).toBe(
				resolveDiagramLayoutCategory('some/process/id', [UNKNOWN]),
			);
			expect(resolveDiagramLayoutCategory('some/id', [name])).toBeUndefined();
		}
	});

	it('smartart-font-table.ts:20 font typeface', () => {
		for (const name of NAMES) {
			expect(resolveFontTable(name)).toBe(resolveFontTable(UNKNOWN));
		}
	});

	it('smartart-layout-interpreter-model.ts:191 alg type', () => {
		const plan = (type: string) =>
			discoverArrangement(() => undefined, {
				rootNode: { algorithm: { type }, constraints: [{ type: 'w', value: 1 }] },
			} as never);
		expect(plan(UNKNOWN)).toBeUndefined();
		for (const name of NAMES) {
			expect(plan(name)).toBeUndefined();
		}
	});

	it('smartart-layout-interpreter-when-var.ts:55 and :56 var argument', () => {
		const run = (argument: string) =>
			evaluateVar({ function: 'var', argument, operator: 'neq', value: 'x' }, {});
		expect(run(UNKNOWN)).toBeUndefined();
		for (const name of [...NAMES, 'valueOf', '__lookupGetter__']) {
			expect(() => run(name), name).not.toThrow();
			expect(run(name), name).toBeUndefined();
		}
	});
});

describe('diagram colours and pictures names', () => {
	const colorDataXml = (fill: string, line: string) =>
		`<dgm:dataModel xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}"><dgm:ptLst><dgm:pt modelId="a"><dgm:prSet/><dgm:spPr><a:solidFill><a:schemeClr val="${fill}"/></a:solidFill><a:ln><a:solidFill><a:schemeClr val="${line}"/></a:solidFill></a:ln></dgm:spPr><dgm:t><a:bodyPr/><a:p><a:r><a:t>A</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst/></dgm:dataModel>`;
	const base = {
		extentEmu: { width: 600 * 9525, height: 350 * 9525 },
		nodes: [{ id: 'a', text: 'A' }],
		scheme: { accent1: '#4472C4' },
	};

	it('layout-preview.ts:58 node fill scheme colour', () => {
		for (const name of NAMES) {
			const data = () =>
				diagramLayoutData({ ...base, source: { dataXml: colorDataXml(name, 'accent1') } });
			expect(data).not.toThrow();
			// Only the line resolves (accent1); the unknown fill name adds nothing.
			expect(data().nodes[0]?.style).toStrictEqual({ strokeColor: '#4472C4' });
		}
	});

	it('layout-preview.ts:62 node line scheme colour', () => {
		for (const name of NAMES) {
			const data = () =>
				diagramLayoutData({ ...base, source: { dataXml: colorDataXml('accent1', name) } });
			expect(data).not.toThrow();
			expect(data().nodes[0]?.style).toStrictEqual({ fillColor: '#4472C4' });
		}
	});

	it('layout-preview.ts:143 colours part scheme colour', () => {
		const roles = (name: string) =>
			diagramLayoutData({
				...base,
				source: {
					colorsXml: BUILTIN_SMARTART_COLORS_XML.replaceAll('val="accent1"', `val="${name}"`),
				},
			}).colorTransform;
		const expected = roles(UNKNOWN);
		for (const name of NAMES) {
			expect(() => roles(name)).not.toThrow();
			expect(roles(name)).toStrictEqual(expected);
		}
	});

	it('picture-layout.ts:44 blip relationship id', () => {
		const dataXml = (relId: string) =>
			`<dgm:dataModel xmlns:dgm="${NS_DGM}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><dgm:ptLst><dgm:pt modelId="a"><dgm:prSet/><dgm:spPr><a:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:spPr><dgm:t><a:bodyPr/><a:p><a:r><a:t>A</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst/></dgm:dataModel>`;
		const capture = (relId: string) => {
			const xml = dataXml(relId);
			return captureDiagramPictures(parseDiagramDataModel(xml), xml, {});
		};
		expect(capture(UNKNOWN)).toStrictEqual({});
		for (const name of NAMES) {
			expect(capture(name)).toStrictEqual({});
		}
	});
});

describe('generated diagram cache names', () => {
	const layoutId = builtinLayoutIdForPreset('basicBlockList')!;
	const source = {
		layoutXml: loadBuiltinSmartArtLayoutXml(layoutId),
		colorsXml: BUILTIN_SMARTART_COLORS_XML,
		quickStyleXml: BUILTIN_SMARTART_QUICK_STYLE_XML,
	};
	const input = {
		source,
		layoutId,
		extentEmu: { width: 600 * 9525, height: 350 * 9525 },
		scheme: { accent1: '#4472C4', lt1: '#FFFFFF', tx1: '#000000' },
	};
	const data = () =>
		writeInsertedDiagramData({
			nodes: [
				{ id: 'a', text: 'Alpha' },
				{ id: 'b', text: 'Beta' },
			],
			layoutId,
			colorsId: 'colors',
			quickStyleId: 'style',
		});

	it('cache.ts:82 authored colours-part scheme colour', () => {
		const run = (name: string) =>
			buildGeneratedDiagramCache(data(), {
				...input,
				source: {
					...source,
					colorsXml: BUILTIN_SMARTART_COLORS_XML.replaceAll('val="accent1"', `val="${name}"`),
				},
			});
		const expected = run(UNKNOWN) === undefined;
		for (const name of NAMES) {
			expect(() => run(name)).not.toThrow();
			expect(run(name) === undefined).toBe(expected);
		}
	});

	it('cache.ts:104 theme effect-style shadow scheme colour', () => {
		const theme = (name: string) =>
			parseThemeFormatScheme(
				parseXml(
					`<a:fmtScheme xmlns:a="${NS_A}" name="t"><a:effectStyleLst><a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="23000" dir="5400000"><a:schemeClr val="${name}"/></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst></a:fmtScheme>`,
				).documentElement,
			);
		const run = (name: string) =>
			buildGeneratedDiagramCache(data(), {
				...input,
				formatScheme: theme(name),
				source: {
					...source,
					quickStyleXml: BUILTIN_SMARTART_QUICK_STYLE_XML.replaceAll(
						'effectRef idx="0"',
						'effectRef idx="1"',
					),
				},
			});
		const expected = run(UNKNOWN) === undefined;
		for (const name of NAMES) {
			expect(() => run(name)).not.toThrow();
			expect(run(name) === undefined).toBe(expected);
		}
	});

	it('cache.ts:91 picture fill relationship id with no resolved part', () => {
		const pictureLayout = 'urn:microsoft.com/office/officeart/2008/layout/PictureGrid';
		const xml = data();
		const nodeId = parseDiagramDataModel(xml).nodes[0]!.modelId;
		const run = (relId: string) =>
			buildGeneratedDiagramCache(xml, {
				...input,
				source: {
					...source,
					layoutXml: loadBuiltinSmartArtLayoutXml(pictureLayout),
					pictures: [
						{
							nodeId,
							fill: {
								kind: 'picture',
								relId,
								sourceXml: `<a:blipFill xmlns:a="${NS_A}" xmlns:r="${NS_R}"><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`,
							},
						},
					],
					pictureParts: {},
				},
			});
		expect(run(UNKNOWN)).toBeUndefined();
		for (const name of NAMES) {
			expect(run(name)).toBeUndefined();
		}
	});
});
