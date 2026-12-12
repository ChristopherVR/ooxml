import type { ParagraphFormatting, RunFormatting } from '../model';
import { WORD_HIGHLIGHT_TOKENS, wordHighlightColors } from '../highlight';
import { halfPoints, signedTwips, twips } from '../units';
import { rtfFrame } from './rtf-frame';
import { control, destination, type RtfControl, type RtfGroup } from './rtf-syntax';

export function subgroups(group: RtfGroup): RtfGroup[] {
	return group.items.filter((item): item is RtfGroup => item.kind === 'group');
}

export function groupText(group: RtfGroup): string {
	return group.items
		.map((item) =>
			item.kind === 'text' ? item.data : item.kind === 'group' ? groupText(item) : '',
		)
		.join('');
}

/** Unicode names and list patterns use the same scoped fallback count as body
 * text. Ignore metadata groups, keeping adjacent code-page bytes together. */
export function rtfLabel(
	group: RtfGroup,
	decode: (raw: string) => string,
	uc = 1,
	field?: (group: RtfGroup, prefix: string, uc: number) => void,
): string {
	const chunks: string[] = [];
	let raw: string[] = [];
	let skip = 0;
	const flush = () => {
		if (raw.length) chunks.push(decode(raw.join('')));
		raw = [];
	};
	for (const item of group.items) {
		if (item.kind === 'text') {
			raw.push(item.data.slice(skip));
			skip = Math.max(0, skip - item.data.length);
		} else if (item.kind === 'group') {
			flush();
			skip = 0;
			const first = item.items[0];
			if (field && destination(item) === 'field') {
				field(item, chunks.join(''), uc);
				chunks.length = 0;
			} else if (first?.kind !== 'control' || first.word !== '*') {
				chunks.push(
					rtfLabel(
						item,
						decode,
						uc,
						field &&
							((part, prefix, count) => {
								field(part, chunks.join('') + prefix, count);
								chunks.length = 0;
							}),
					),
				);
			}
		} else if (item.kind === 'control') {
			if (item.word === 'uc' && item.value !== undefined && item.value >= 0 && item.value <= 255)
				uc = item.value;
			if (item.word === 'u' && item.value !== undefined && Number.isInteger(item.value)) {
				flush();
				chunks.push(String.fromCharCode(item.value));
				skip = uc;
			} else if (skip && item.word.length === 1) skip--;
		}
	}
	flush();
	return chunks.join('');
}

const UNDERLINES = new Map<string, NonNullable<RunFormatting['underlineStyle']>>([
	['ulw', 'words'],
	['uldb', 'double'],
	['ulth', 'thick'],
	['uld', 'dotted'],
	['ulthd', 'dottedHeavy'],
	['uldash', 'dash'],
	['ulthdash', 'dashedHeavy'],
	['ulldash', 'dashLong'],
	['ulthldash', 'dashLongHeavy'],
	['uldashd', 'dotDash'],
	['ulthdashd', 'dashDotHeavy'],
	['uldashdd', 'dotDotDash'],
	['ulthdashdd', 'dashDotDotHeavy'],
	['ulwave', 'wave'],
	['ulhwave', 'wavyHeavy'],
	['ululdbwave', 'wavyDouble'],
]);

type Stop = NonNullable<ParagraphFormatting['tabStops']>[number];
const ALIGN = new Map<string, Stop['align']>([
	['tqr', 'right'],
	['tqc', 'center'],
	['tqdec', 'decimal'],
	['tqclear', 'clear'],
]);
const LEADERS = new Map<string, NonNullable<Stop['leader']>>([
	['tldot', 'dot'],
	['tlmdot', 'middleDot'],
	['tlhyph', 'hyphen'],
	['tlul', 'underscore'],
	['tlth', 'heavy'],
	['tleq', 'heavy'],
]);

export class RtfFormatting {
	private readonly stops = new WeakMap<ParagraphFormatting, Partial<Stop>>();
	readonly fonts = new Map<number, string>();
	readonly colors: (string | undefined)[] = [];
	readonly defaultRun: RunFormatting = {};
	readonly embeddedFonts: { id: number; group: RtfGroup }[] = [];

	constructor(root: RtfGroup, decode: (raw: string) => string) {
		const groups = subgroups(root);
		const fontTable = groups.find((group) => destination(group) === 'fonttbl');
		if (fontTable) {
			// Both grouped and older ungrouped font tables are valid RTF.
			for (const entry of [fontTable, ...subgroups(fontTable)]) {
				let id: number | undefined;
				let raw = '';
				let named = false;
				for (const item of entry.items) {
					if (item.kind === 'control' && item.word === 'f') {
						id = item.value;
						raw = '';
						named = false;
					}
					if (id === undefined) continue;
					if (item.kind === 'group' && destination(item) === 'fontemb')
						this.embeddedFonts.push({ id, group: item });
					if (item.kind !== 'text' || named) continue;
					raw += item.data;
					const end = raw.indexOf(';');
					if (end < 0) continue;
					const name = decode(raw.slice(0, end)).trim();
					if (name) this.fonts.set(id, name);
					named = true;
				}
			}
		}
		const font = this.fonts.get(control(root, 'deff') ?? 0);
		if (font) this.defaultRun.fontFamily = font;
		let rgb: number[] = [];
		for (const item of groups.find((group) => destination(group) === 'colortbl')?.items ?? []) {
			if (item.kind === 'control') {
				const channel = ['red', 'green', 'blue'].indexOf(item.word);
				if (channel >= 0) rgb[channel] = Math.min(255, Math.max(0, item.value ?? 0));
			} else if (item.kind === 'text') {
				for (const char of item.data) {
					if (char !== ';') continue;
					this.colors.push(
						rgb.length
							? `#${[0, 1, 2].map((i) => (rgb[i] ?? 0).toString(16).padStart(2, '0')).join('')}`
							: undefined,
					);
					rgb = [];
				}
			}
		}
	}

	apply(item: RtfControl, run: RunFormatting, para: ParagraphFormatting): void {
		const { word, value } = item;
		const on = value !== 0;
		const underline = UNDERLINES.get(word);
		if (underline) {
			run.underline = on;
			if (on) run.underlineStyle = underline;
			else delete run.underlineStyle;
			return;
		}
		const align = ALIGN.get(word);
		const leader = LEADERS.get(word);
		if (align || leader) {
			const stop = this.stops.get(para) ?? {};
			if (align) stop.align = align;
			if (leader) stop.leader = leader;
			this.stops.set(para, stop);
			return;
		}
		switch (word) {
			case 'b':
				run.bold = on;
				break;
			case 'i':
				run.italic = on;
				break;
			case 'ul':
				run.underline = on;
				delete run.underlineStyle;
				break;
			case 'ulnone':
				run.underline = false;
				delete run.underlineStyle;
				break;
			case 'ulc': {
				const color = this.colors[value ?? 0];
				if (color) run.underlineColor = color;
				else delete run.underlineColor;
				break;
			}
			case 'highlight': {
				const color = this.colors[value ?? 0];
				const token = WORD_HIGHLIGHT_TOKENS.find(
					(key) => key !== 'none' && wordHighlightColors[key] === color,
				);
				if (token) run.highlight = token;
				else if (color) run.shadingFill = color;
				else run.highlight = 'none';
				break;
			}
			case 'striked':
				run.doubleStrike = on;
				break;
			case 'outl':
				run.outline = on;
				break;
			case 'shad':
				run.shadow = on;
				break;
			case 'embo':
				run.emboss = on;
				break;
			case 'impr':
				run.imprint = on;
				break;
			case 'v':
				run.vanish = on;
				break;
			case 'noproof':
				run.noProof = on;
				break;
			case 'kerning':
				if (value !== undefined && value >= 0 && value <= 3276)
					run.kerningHalfPoints = halfPoints(value);
				break;
			case 'expnd':
			case 'expndtw':
				if (value !== undefined && Math.abs(value) <= 31680)
					run.characterSpacingTwips = signedTwips(value * (word === 'expnd' ? 5 : 1));
				break;
			case 'charscalex':
				if (value !== undefined && value >= 0 && value <= 600) run.textScalePercent = value;
				break;
			case 'up':
			case 'dn':
				if (Math.abs(value ?? 6) <= 3168)
					run.positionHalfPoints = halfPoints((word === 'up' ? 1 : -1) * (value ?? 6));
				break;
			case 'strike':
				run.strike = on;
				break;
			case 'caps':
				run.caps = on;
				break;
			case 'scaps':
				run.smallCaps = on;
				break;
			case 'super':
				run.verticalAlign = 'superscript';
				break;
			case 'sub':
				run.verticalAlign = 'subscript';
				break;
			case 'nosupersub':
				run.verticalAlign = 'baseline';
				break;
			case 'f': {
				const name = value === undefined ? undefined : this.fonts.get(value);
				if (name) run.fontFamily = name;
				break;
			}
			case 'fs':
				if (value && value > 0 && value <= 3276) run.fontSize = value / 2;
				break;
			case 'cf':
				run.color = this.colors[value ?? 0] ?? 'auto';
				break;
			case 'ql':
				para.align = 'left';
				break;
			case 'qr':
				para.align = 'right';
				break;
			case 'qc':
				para.align = 'center';
				break;
			case 'qj':
				para.align = 'justify';
				break;
			case 'keep':
				para.keepLines = on;
				break;
			case 'keepn':
				para.keepNext = on;
				break;
			case 'widctlpar':
				para.widowControl = on;
				break;
			case 'nowidctlpar':
				para.widowControl = !on;
				break;
			case 'contextualspace':
				para.contextualSpacing = on;
				break;
			case 'noline':
				para.suppressLineNumbers = on;
				break;
			case 'outlinelevel':
				if (value !== undefined && value >= 0 && value <= 9)
					para.outlineLevel = value === 9 ? 0 : value + 1;
				break;
			case 'sl':
				if (value !== undefined && Math.abs(value) <= 31680) {
					para.lineSpacingTwips = signedTwips(Math.abs(value) || 240);
					para.lineSpacingRule = value < 0 ? 'exact' : value ? 'atLeast' : 'auto';
				}
				break;
			case 'slmult':
				if (on && para.lineSpacingRule === 'atLeast') para.lineSpacingRule = 'auto';
				break;
			case 'tx':
			case 'tb': {
				const stop = this.stops.get(para);
				this.stops.delete(para);
				if (value === undefined || Math.abs(value) > 31680) break;
				const tabs = (para.tabStops ?? []).filter((tab) => tab.posTwips !== value);
				if (tabs.length < 64) {
					tabs.push({
						...stop,
						posTwips: signedTwips(value),
						align: word === 'tb' ? 'bar' : (stop?.align ?? 'left'),
					});
					para.tabStops = tabs;
				}
				break;
			}
			case 'pagebb':
				para.pageBreakBefore = on;
				break;
			case 'rtlpar':
				para.direction = 'rtl';
				break;
			case 'ltrpar':
				para.direction = 'ltr';
				break;
			case 'sb':
			case 'sa':
				if (value !== undefined && value >= 0 && value <= 31680)
					para[word === 'sb' ? 'spacingBeforeTwips' : 'spacingAfterTwips'] = twips(value);
				break;
			case 'li':
			case 'ri':
				if (value !== undefined && Math.abs(value) <= 31680)
					para[word === 'li' ? 'indentLeftTwips' : 'indentRightTwips'] = signedTwips(value);
				break;
			case 'fi':
				if (value !== undefined && Math.abs(value) <= 31680) {
					if (value >= 0) {
						para.firstLineTwips = twips(value);
						delete para.hangingTwips;
					} else {
						para.hangingTwips = twips(-value);
						delete para.firstLineTwips;
					}
				}
				break;
			default:
				rtfFrame(para, item);
		}
	}
}
