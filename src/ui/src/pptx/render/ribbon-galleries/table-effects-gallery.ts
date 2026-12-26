/**
 * Table Design > Effects: Cell Bevel on the selected cells (or all of them), Shadow (Outer, Inner,
 * and Perspective) and Reflection on the whole table, with the presets of the Shape Effects menu.
 *
 * The table's own effects are `a:tblPr/a:effectLst`; a cell's bevel is `a:tcPr/a:cell3D`.
 *
 * @module render/ribbon-galleries/table-effects-gallery
 */
import type { ParsedTableStyleEffect, PptxTableData, XmlObject } from 'ooxml-core/pptx';
import {
	BEVEL_PRESETS,
	REFLECTION_BLUR_EMU,
	REFLECTION_PRESETS,
	SHADOW_INNER_PRESETS,
	SHADOW_OUTER_PRESETS,
	SHADOW_PERSPECTIVE_PRESETS,
} from 'ooxml-core/drawingml';
import type { ReflectionPresetSpec, ShadowPresetSpec } from 'ooxml-core/drawingml';

import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryApplyResult, RibbonGalleryContext } from './gallery-types';
import { EFFECT_TILE } from './shape-effects-entries';
import type { ShapeEffectEntry } from './shape-effects-entries';
import { shapeEffectSections } from './shape-effects-sections';
import { styleCells } from './table-layout-ops';

const SHADOWS = ['outerShdw', 'innerShdw', 'prstShdw'];
const KEY = 'pptx.gallery.tableDesign.effects';

const attributes = (values: Readonly<Record<string, string | number | undefined>>): XmlObject =>
	Object.fromEntries(
		Object.entries(values)
			.filter(([, value]) => value !== undefined)
			.map(([name, value]) => [`@_${name}`, String(value)]),
	);

const shadowXml = (spec: ShadowPresetSpec, shadowKind: 'outerShdw' | 'innerShdw'): XmlObject => ({
	...attributes(
		shadowKind === 'innerShdw'
			? {
					blurRad: spec.blurEmu,
					dist: spec.distEmu,
					dir: spec.dir,
				}
			: {
					blurRad: spec.blurEmu,
					dist: spec.distEmu,
					dir: spec.dir,
					sx: spec.sx,
					sy: spec.sy,
					kx: spec.kx,
					algn: spec.algn,
					rotWithShape: 0,
				},
	),
	'a:prstClr': {
		'@_val': 'black',
		...(spec.alpha !== undefined && { 'a:alpha': { '@_val': String(spec.alpha) } }),
	},
});

const reflectionXml = (spec: ReflectionPresetSpec): XmlObject =>
	attributes({
		blurRad: REFLECTION_BLUR_EMU,
		stA: spec.stA,
		endA: spec.endA,
		endPos: spec.endPos,
		dist: spec.distEmu,
		dir: 5400000,
		sy: -100000,
		algn: 'bl',
		rotWithShape: 0,
	});

/** The chain with `kinds` replaced by `effect`, in the order `a:effectLst` needs. */
function withEffect(
	data: PptxTableData,
	kinds: readonly string[],
	effect: ParsedTableStyleEffect | null,
): PptxTableData {
	const kept = (data.tableEffects ?? []).filter(
		({ kind }) => kind !== 'effectDag' && !kinds.includes(kind),
	);
	const order = ['blur', 'fillOverlay', 'glow', 'innerShdw', 'outerShdw', 'prstShdw', 'reflection'];
	const rank = ({ kind }: ParsedTableStyleEffect) => (order.indexOf(kind) + 99) % 99;
	const tableEffects = [...kept, ...(effect ? [effect] : [])].sort((a, b) => rank(a) - rank(b));
	return { ...data, tableEffects };
}

/** Whether `chain` holds an effect with the preset's own numbers. */
function carries(data: PptxTableData | undefined, kind: string, xml: XmlObject): boolean {
	const own = data?.tableEffects?.find((effect) => effect.kind === kind)?.xml;
	if (!own) return false;
	return ['@_dist', '@_dir', '@_blurRad', '@_sx', '@_sy', '@_kx', '@_stA', '@_endPos'].every(
		(name) => Number(own[name] ?? 0) === Number(xml[name] ?? 0),
	);
}

type Pick =
	| { kind: 'bevel'; preset: string | null }
	| { kind: 'shadow'; shadowKind: 'outerShdw' | 'innerShdw' | null; spec: ShadowPresetSpec | null }
	| { kind: 'reflection'; spec: ReflectionPresetSpec | null };

interface Entry {
	view: ShapeEffectEntry;
	pick: Pick;
}

const SECTIONS = [
	{ id: 'bevel', key: `${KEY}.cellBevel`, title: 'Cell Bevel', columns: 4 },
	{
		id: 'shadow',
		key: 'pptx.gallery.shapeEffects.section.shadow',
		title: 'Shadow',
		columns: 3,
	},
	{
		id: 'reflection',
		key: 'pptx.gallery.shapeEffects.section.reflection',
		title: 'Reflection',
		columns: 3,
	},
] as const;

/** The menu's entries, drawn and named as in Shape Effects, with what each does to a table. */
function sectionsOf(ctx: RibbonGalleryContext) {
	const shape = new Map(shapeEffectSections(ctx).map((section) => [section.id, section.entries]));
	const entries = (id: string) => shape.get(id) ?? [];
	const zip = (id: string, picks: readonly Pick[]): Entry[] =>
		entries(id).flatMap((view, index) => (picks[index] ? [{ view, pick: picks[index] }] : []));
	const contents: Record<string, Entry[]> = {
		bevel: [
			...zip('bevel', [{ kind: 'bevel', preset: null }]),
			...zip(
				'bevel-variations',
				BEVEL_PRESETS.map(({ preset }): Pick => ({ kind: 'bevel', preset })),
			),
		],
		shadow: [
			...zip('shadow', [{ kind: 'shadow', shadowKind: null, spec: null }]),
			...zip(
				'shadow-outer',
				SHADOW_OUTER_PRESETS.map((spec): Pick => ({
					kind: 'shadow',
					shadowKind: 'outerShdw',
					spec,
				})),
			),
			...zip(
				'shadow-inner',
				SHADOW_INNER_PRESETS.map((spec): Pick => ({
					kind: 'shadow',
					shadowKind: 'innerShdw',
					spec,
				})),
			),
			...zip(
				'shadow-perspective',
				SHADOW_PERSPECTIVE_PRESETS.map((spec): Pick => ({
					kind: 'shadow',
					shadowKind: 'outerShdw',
					spec,
				})),
			),
		],
		reflection: [
			...zip('reflection', [{ kind: 'reflection', spec: null }]),
			...zip(
				'reflection-variations',
				REFLECTION_PRESETS.map((spec): Pick => ({ kind: 'reflection', spec })),
			),
		],
	};
	return SECTIONS.map((section) => ({ ...section, entries: contents[section.id]! }));
}

function applied(pick: Pick, ctx: RibbonGalleryContext): boolean {
	const data = ctx.element?.type === 'table' ? ctx.element.tableData : undefined;
	if (!data) return false;
	if (pick.kind === 'bevel') {
		const chosen = ctx.selectedTableCells ?? [];
		const cells = chosen.length
			? chosen.map(({ row, column }) => data.rows[row]?.cells[column])
			: data.rows.flatMap((row) => row.cells);
		return cells.every((cell) => (cell?.style?.cell3D?.bevelPreset ?? null) === pick.preset);
	}
	const kinds = pick.kind === 'shadow' ? SHADOWS : ['reflection'];
	if (!pick.spec) return !data.tableEffects?.some(({ kind }) => kinds.includes(kind));
	return pick.kind === 'shadow'
		? carries(data, pick.shadowKind!, shadowXml(pick.spec, pick.shadowKind!))
		: carries(data, 'reflection', reflectionXml(pick.spec));
}

export const TABLE_EFFECTS_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		return {
			id: 'tableEffects',
			labelKey: KEY,
			label: 'Effects',
			disabled: ctx.element?.type !== 'table',
			sections: sectionsOf(ctx).map(({ id, key, title, columns, entries }) => ({
				id,
				titleKey: key,
				title,
				columns,
				tileWidth: EFFECT_TILE.width,
				tileHeight: EFFECT_TILE.height,
				items: entries.map(({ view, pick }) => ({
					id: view.id,
					labelKey: view.labelKey,
					...(view.labelParams && { labelParams: view.labelParams }),
					label: view.label,
					previewSvg: view.preview(),
					applied: applied(pick, ctx),
				})),
			})),
		};
	},
	apply(itemId, ctx): RibbonGalleryApplyResult | null {
		const element = ctx.element;
		if (element?.type !== 'table' || !element.tableData) return null;
		const pick = sectionsOf(ctx)
			.flatMap(({ entries }) => entries)
			.find(({ view }) => view.id === itemId)?.pick;
		if (!pick) return null;
		if (pick.kind === 'bevel') {
			const cells = ctx.selectedTableCells ?? [];
			return pick.preset
				? styleCells(element, cells, { cell3D: { bevelPreset: pick.preset } })
				: styleCells(element, cells, {}, ['cell3D']);
		}
		const tableData =
			pick.kind === 'shadow'
				? withEffect(
						element.tableData,
						SHADOWS,
						pick.spec && {
							kind: pick.shadowKind!,
							xml: shadowXml(pick.spec, pick.shadowKind!),
						},
					)
				: withEffect(
						element.tableData,
						['reflection'],
						pick.spec && { kind: 'reflection', xml: reflectionXml(pick.spec) },
					);
		return { kind: 'element', elementId: element.id, patch: { tableData } };
	},
};
