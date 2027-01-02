// "Format all cells based on their values": 2- and 3-color scales, data bars and icon sets, with
// threshold types (lowest / highest value, number, percent, percentile, formula) and colours.
import type {
	CellAddress,
	CfvoThreshold,
	Color,
	ConditionalRule,
	IconChoice,
} from 'ooxml-core/xlsx';
import { ICON_SETS, iconCount, iconSvg, iconThresholds } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { svgNode } from '../grid/dom';
import type { PanelRead, RulePanel } from './cf-rule-panels';
import { checkbox, el, field, row, select, textInput } from './fields';
import { formulaShown, formulaTyped } from './reference-style';

type Style = '2color' | '3color' | 'dataBar' | 'iconSet';
type CfvoType = CfvoThreshold['type'];

const TYPES: ReadonlyArray<readonly [CfvoType, string]> = [
	['min', 'Lowest Value'],
	['max', 'Highest Value'],
	['num', 'Number'],
	['percent', 'Percent'],
	['percentile', 'Percentile'],
	['formula', 'Formula'],
];

const hex = (c: Color | undefined, fallback: string): string =>
	`#${(c?.rgb ?? fallback).slice(-6)}`;
const argb = (css: string): Color => ({ rgb: `FF${css.replace('#', '').toUpperCase()}` });

const isNumber = (text: string): boolean => Number.isFinite(Number(text));

interface Point {
	element: HTMLElement;
	type: HTMLSelectElement;
	value: HTMLInputElement;
	color: HTMLInputElement;
}

function point(
	ctx: EditorContext,
	label: string,
	types: CfvoType[],
	initial: CfvoType,
	color?: string,
): Point {
	const type = select(
		ctx,
		TYPES.filter(([t]) => types.includes(t)),
		initial,
	);
	const value = textInput(ctx);
	const pick = el(ctx, 'input', 'xve-input');
	pick.type = 'color';
	pick.value = color ?? '#000000';
	const fields: HTMLElement[] = [
		field(ctx, `${label} type`, type),
		field(ctx, `${label} value`, value),
	];
	if (color) fields.push(field(ctx, `${label} color`, pick));
	const sync = (): void => {
		value.disabled = type.value === 'min' || type.value === 'max';
	};
	type.addEventListener('change', sync);
	sync();
	return { element: row(ctx, ...fields), type, value, color: pick };
}

/** With `formulas`, a value can be a formula whatever its type, as in Excel: it starts with `=`. */
const readPoint = (
	p: Point,
	formulas: boolean,
): CfvoThreshold | { error: string; control: HTMLElement } => {
	const type = p.type.value as CfvoType;
	if (type === 'min' || type === 'max') return { type };
	const typed = p.value.value.trim();
	const raw = typed.replace(/^=/, '');
	if (!raw) return { error: 'Enter a value.', control: p.value };
	if (type !== 'formula' && !isNumber(raw) && !(formulas && raw !== typed))
		return { error: 'Enter a valid number.', control: p.value };
	return { type, value: raw };
};

const loadPoint = (p: Point, cfvo: CfvoThreshold | undefined, color?: Color): void => {
	if (cfvo) {
		p.type.value = cfvo.type;
		p.value.value = cfvo.value ?? '';
		p.type.dispatchEvent(new Event('change'));
	}
	if (color) p.color.value = hex(color, '000000');
};

type Pick = IconChoice | null;

const iconKey = (icon: Pick): string => (icon ? `${icon.set}:${icon.index}` : '');

/** The icons of a set, from the lowest values up. */
function setIcons(set: string, reverse: boolean): Pick[] {
	const icons = Array.from({ length: iconCount(set) }, (_v, index) => ({ set, index }));
	return reverse ? icons.reverse() : icons;
}

/** One list per icon of the rule: any icon of any set, or none. */
function iconPicks(ctx: EditorContext) {
	const element = el(ctx, 'div', 'xve-cf-icons');
	const options: (readonly [string, string])[] = [
		['', ctx.t('No Cell Icon')],
		...ICON_SETS.flatMap(([set, label]) =>
			setIcons(set, false).map((icon, i) => [iconKey(icon), `${ctx.t(label)} ${i + 1}`] as const),
		),
	];
	let lists: HTMLSelectElement[] = [];
	const read = (): Pick[] =>
		lists.map(({ value }) => {
			const [set, index] = value.split(':');
			return set ? { set, index: Number(index) } : null;
		});
	const show = (icons: readonly Pick[]): void => {
		lists = [];
		element.replaceChildren(
			...icons.map((icon, i) => {
				const list = select(ctx, options, iconKey(icon), true);
				const sample = el(ctx, 'span', 'xve-cf-icon-sample');
				const draw = (): void => {
					const at = lists.indexOf(list);
					const chosen = read()[at];
					sample.replaceChildren(
						...(chosen
							? [svgNode(sample.ownerDocument, iconSvg(chosen.set, chosen.index, 16))]
							: []),
					);
				};
				lists.push(list);
				list.addEventListener('change', draw);
				draw();
				return row(ctx, sample, field(ctx, `Icon ${i + 1}`, list));
			}),
		);
	};
	return { element, show, read };
}

/** The value scales; the relative references of their formulas are measured from `base`. */
export function valuesPanel(ctx: EditorContext, base: CellAddress = { row: 0, col: 0 }): RulePanel {
	const isFormula = ({ type, value }: CfvoThreshold): boolean =>
		!!value && (type === 'formula' || !isNumber(value));
	const loadAt = (p: Point, cfvo: CfvoThreshold | undefined, color?: Color): void => {
		const shown = cfvo && isFormula(cfvo) ? formulaShown(ctx, cfvo.value!, base) : undefined;
		loadPoint(
			p,
			cfvo && shown !== undefined
				? { ...cfvo, value: cfvo.type === 'formula' ? shown.slice(1) : shown }
				: cfvo,
			color,
		);
	};
	const readAt = (p: Point, formulas = false): ReturnType<typeof readPoint> => {
		const read = readPoint(p, formulas);
		return 'type' in read && isFormula(read)
			? { ...read, value: formulaTyped(ctx, read.value!, base) }
			: read;
	};
	const style = select(
		ctx,
		[
			['2color', '2-Color Scale'],
			['3color', '3-Color Scale'],
			['dataBar', 'Data Bar'],
			['iconSet', 'Icon Set'],
		],
		'2color',
	);
	const all: CfvoType[] = ['min', 'max', 'num', 'percent', 'percentile', 'formula'];
	const min = point(
		ctx,
		'Minimum',
		['min', 'num', 'percent', 'percentile', 'formula'],
		'min',
		'#F8696B',
	);
	const mid = point(
		ctx,
		'Midpoint',
		['num', 'percent', 'percentile', 'formula'],
		'percentile',
		'#FFEB84',
	);
	mid.value.value = '50';
	const max = point(
		ctx,
		'Maximum',
		['max', 'num', 'percent', 'percentile', 'formula'],
		'max',
		'#63BE7B',
	);
	const bar = el(ctx, 'input', 'xve-input');
	bar.type = 'color';
	bar.value = '#638EC6';
	const barField = field(ctx, 'Bar color', bar);
	const iconSet = select(ctx, ICON_SETS, '3Arrows');
	const reverse = checkbox(ctx, 'Reverse Icon Order');
	const iconOnly = checkbox(ctx, 'Show Icon Only');
	const iconFormula = textInput(ctx);
	const iconRows = el(ctx, 'div', 'xve-cf-icons');
	const picks = iconPicks(ctx);
	let icons: Point[] = [];
	const buildIcons = (): void => {
		const n = iconCount(iconSet.value);
		const defaults = iconThresholds(n);
		icons = defaults.slice(1).map((cfvo, i) => {
			const p = point(
				ctx,
				`Icon ${i + 2}`,
				all.filter((t) => t !== 'min' && t !== 'max'),
				'percent',
			);
			p.value.value = cfvo.value ?? '';
			return p;
		});
		iconRows.replaceChildren(...icons.map((p) => p.element));
		picks.show(setIcons(iconSet.value, reverse.input.checked));
	};
	reverse.input.addEventListener('change', () => picks.show(picks.read().reverse()));
	iconSet.addEventListener('change', buildIcons);
	buildIcons();
	const iconFields = el(ctx, 'div');
	iconFields.append(
		field(ctx, 'Icon Style', iconSet),
		reverse.wrapper,
		iconOnly.wrapper,
		picks.element,
		iconRows,
		field(ctx, 'Show icons only where this formula is true (optional):', iconFormula),
	);
	const sync = (): void => {
		const v = style.value as Style;
		min.element.hidden = v === 'iconSet';
		max.element.hidden = v === 'iconSet';
		mid.element.hidden = v !== '3color';
		barField.hidden = v !== 'dataBar';
		iconFields.hidden = v !== 'iconSet';
		for (const p of [min, max]) {
			const colorField = p.color.closest('label');
			if (colorField) colorField.hidden = v === 'dataBar';
		}
	};
	style.addEventListener('change', sync);
	sync();
	const element = el(ctx, 'div', 'xve-cf-panel');
	element.append(
		field(ctx, 'Format Style', style),
		min.element,
		mid.element,
		max.element,
		barField,
		iconFields,
	);
	return {
		element,
		styled: false,
		load(rule) {
			if (rule.type === 'colorScale') {
				const three = rule.colors.length >= 3;
				style.value = three ? '3color' : '2color';
				loadAt(min, rule.thresholds[0], rule.colors[0]);
				if (three) loadAt(mid, rule.thresholds[1], rule.colors[1]);
				loadAt(max, rule.thresholds[three ? 2 : 1], rule.colors[three ? 2 : 1]);
			} else if (rule.type === 'dataBar') {
				style.value = 'dataBar';
				loadAt(min, rule.min);
				loadAt(max, rule.max);
				bar.value = hex(rule.color, '638EC6');
			} else if (rule.type === 'iconSet') {
				style.value = 'iconSet';
				iconSet.value = rule.iconSet;
				reverse.input.checked = !!rule.reverse && !rule.icons;
				buildIcons();
				if (rule.icons) picks.show(rule.icons);
				rule.thresholds.slice(1).forEach((cfvo, i) => {
					const p = icons[i];
					if (p) loadAt(p, cfvo);
				});
				iconOnly.input.checked = rule.showValue === false;
				iconFormula.value = rule.formula === undefined ? '' : formulaShown(ctx, rule.formula, base);
			}
			sync();
		},
		read(): PanelRead {
			const v = style.value as Style;
			if (v === 'iconSet') {
				const thresholds: CfvoThreshold[] = [{ type: 'percent', value: '0' }];
				for (const p of icons) {
					const r = readAt(p, true);
					if ('error' in r) return r;
					thresholds.push(r);
				}
				const rule: ConditionalRule = {
					type: 'iconSet',
					iconSet: iconSet.value,
					thresholds,
					priority: 1,
				};
				const chosen = picks.read();
				const same = (list: readonly Pick[]) =>
					list.every((icon, i) => iconKey(icon) === iconKey(chosen[i] ?? null));
				if (same(setIcons(iconSet.value, true))) rule.reverse = true;
				else if (!same(setIcons(iconSet.value, false))) rule.icons = chosen;
				if (iconOnly.input.checked) rule.showValue = false;
				if (iconFormula.value.trim()) {
					const formula = formulaTyped(ctx, iconFormula.value, base);
					if (!formula) return { error: 'Enter a formula.', control: iconFormula };
					rule.formula = formula;
				}
				return rule;
			}
			const points = v === '3color' ? [min, mid, max] : [min, max];
			const thresholds: CfvoThreshold[] = [];
			for (const p of points) {
				const r = readAt(p);
				if ('error' in r) return r;
				thresholds.push(r);
			}
			if (v === 'dataBar')
				return {
					type: 'dataBar',
					min: thresholds[0]!,
					max: thresholds[1]!,
					color: argb(bar.value),
					priority: 1,
				};
			return {
				type: 'colorScale',
				thresholds,
				colors: points.map((p) => argb(p.color.value)),
				priority: 1,
			};
		},
		focus: () => style.focus(),
	};
}
