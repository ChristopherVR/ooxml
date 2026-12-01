import type { ParagraphFormatting, RunFormatting } from '../model';
import { signedTwips, twips } from '../units';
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

export class RtfFormatting {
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
		switch (word) {
			case 'b':
				run.bold = on;
				break;
			case 'i':
				run.italic = on;
				break;
			case 'ul':
				run.underline = on;
				break;
			case 'ulnone':
				run.underline = false;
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
					if (value >= 0) para.firstLineTwips = twips(value);
					else para.hangingTwips = twips(-value);
				}
				break;
		}
	}
}
