import type { DocumentModel, ParagraphFormatting, RunFormatting } from '../model';
import type {
	NumberingCatalog,
	NumberingLevelDefinition,
	NumberingMarkerFormat,
} from '../numbering-model';
import { twips } from '../units';
import { rtfLabel, subgroups, type RtfFormatting } from './rtf-format';
import { control, destination, type RtfGroup } from './rtf-syntax';
import { wordNumberFormat } from './word-number-format';

function enabled(group: RtfGroup, word: string): boolean {
	return group.items.some(
		(item) => item.kind === 'control' && item.word === word && item.value !== 0,
	);
}

export function rtfStyles(
	root: RtfGroup,
	model: DocumentModel,
	formatting: RtfFormatting,
	decode: (raw: string) => string,
) {
	const paragraph = new Map<number, string>();
	const character = new Map<number, string>();
	model.characterStyles!.docDefaults = { fontSize: 12, ...formatting.defaultRun };
	model.paragraphStyles!.docDefaults = {};
	const sheet = subgroups(root).find((group) => destination(group) === 'stylesheet');
	const records = [];
	for (const group of sheet ? subgroups(sheet) : []) {
		const s = control(group, 's');
		const cs = control(group, 'cs');
		const number = s ?? cs;
		if (number === undefined || !Number.isSafeInteger(number) || number < 0) continue;
		const type: 'character' | 'paragraph' = s === undefined ? 'character' : 'paragraph';
		const ids = type === 'paragraph' ? paragraph : character;
		const id = s === 0 ? 'Normal' : `Rtf${type}${number}`;
		ids.set(number, id);
		records.push({ id, type, ids, group });
	}
	for (const { id, type, ids, group } of records) {
		const name = rtfLabel(group, decode).split(';')[0]?.trim() || id;
		const parent = ids.get(control(group, 'sbasedon') ?? -1);
		const priority = control(group, 'spriority');
		const linkedStyle = (type === 'paragraph' ? character : paragraph).get(
			control(group, 'slink') ?? -1,
		);
		const next = paragraph.get(control(group, 'snext') ?? -1);
		const meta = {
			id,
			name,
			customStyle: id !== 'Normal',
			...(parent && parent !== id && { basedOn: parent }),
			...(linkedStyle && { linkedStyle }),
			...(priority !== undefined && priority >= 0 && priority <= 99 && { uiPriority: priority }),
			...(enabled(group, 'sqformat') && { quickFormat: true }),
			...(enabled(group, 'shidden') && { hidden: true }),
			...(enabled(group, 'ssemihidden') && { semiHidden: true }),
			...(enabled(group, 'sunhideused') && { unhideWhenUsed: true }),
		};
		const run: RunFormatting = {};
		const para: ParagraphFormatting = {};
		for (const item of group.items) if (item.kind === 'control') formatting.apply(item, run, para);
		model.characterStyles!.styles[id] = { ...meta, type, formatting: run };
		if (type === 'paragraph')
			model.paragraphStyles!.styles[id] = {
				...meta,
				...(id === 'Normal' && { isDefault: true }),
				...(next && { next }),
				formatting: para,
			};
	}
	return { paragraph, character };
}

function listLevel(
	level: number,
	group: RtfGroup,
	formatting: RtfFormatting,
	decode: (raw: string) => string,
): NumberingLevelDefinition {
	const numFmt =
		wordNumberFormat(control(group, 'levelnfcn') ?? control(group, 'levelnfc') ?? 0) ?? 'decimal';
	const text = subgroups(group).find((part) => destination(part) === 'leveltext');
	const raw = text ? rtfLabel(text, decode) : '';
	const pattern = raw.slice(1, 1 + raw.charCodeAt(0));
	const lvlText =
		numFmt === 'bullet'
			? pattern.replace(/[\x00-\x1f]/g, '') || '\u2022'
			: numFmt === 'none'
				? ''
				: pattern.replace(/[\x00-\x08]/g, (c) => `%${c.charCodeAt(0) + 1}`) || `%${level + 1}.`;
	const run: RunFormatting = {};
	const para: ParagraphFormatting = {};
	for (const item of group.items) if (item.kind === 'control') formatting.apply(item, run, para);
	const markerFormat: NumberingMarkerFormat = {};
	if (run.fontFamily) markerFormat.fontFamily = run.fontFamily;
	if (run.fontSize) markerFormat.fontSizeHalfPoints = run.fontSize * 2;
	if (run.color && run.color !== 'auto') markerFormat.color = run.color;
	for (const key of ['bold', 'italic', 'caps', 'underline', 'strike', 'doubleStrike'] as const)
		if (run[key] !== undefined) markerFormat[key] = run[key];
	const alignment = control(group, 'leveljcn') ?? control(group, 'leveljc');
	const follow = control(group, 'levelfollow');
	const tab = para.tabStops?.find((stop) => stop.posTwips >= 0);
	return {
		level,
		numFmt,
		lvlText,
		start: Math.max(0, Math.min(2147483647, control(group, 'levelstartat') ?? 1)),
		suffix: follow === 2 ? 'none' : follow === 1 ? 'space' : 'tab',
		...(alignment !== undefined && {
			lvlJc:
				alignment === 1
					? 'center'
					: (alignment === 2) !== (para.direction === 'rtl')
						? 'right'
						: 'left',
		}),
		...(enabled(group, 'levellegal') && { isLgl: true }),
		...(enabled(group, 'levelnorestart') && { lvlRestart: 0 }),
		...(Object.keys(markerFormat).length && { markerFormat }),
		...(tab && { tabStopTwips: twips(tab.posTwips) }),
		...(para.indentLeftTwips !== undefined && { indentLeftTwips: para.indentLeftTwips }),
		...(para.hangingTwips !== undefined && { hangingTwips: para.hangingTwips }),
		...(para.firstLineTwips !== undefined && { firstLineTwips: para.firstLineTwips }),
	};
}

export function rtfLists(
	root: RtfGroup,
	model: DocumentModel,
	formatting: RtfFormatting,
	decode: (raw: string) => string,
): Map<number, number> {
	const groups = subgroups(root);
	const table = groups.find((group) => destination(group) === 'listtable');
	const overrides = groups.find((group) => destination(group) === 'listoverridetable');
	const listIds = new Map<number, string>();
	const instances = new Map<number, number>();
	const catalog: NumberingCatalog = { abstractNums: {}, nums: {}, warnings: [] };
	for (const list of table ? subgroups(table) : []) {
		const sourceId = control(list, 'listid');
		if (sourceId === undefined || destination(list) !== 'list') continue;
		const id = String(listIds.size + 1);
		if (listIds.has(sourceId)) continue;
		listIds.set(sourceId, id);
		const levels: Record<number, NumberingLevelDefinition> = {};
		const sourceLevels = subgroups(list).filter((group) => destination(group) === 'listlevel');
		for (const [level, group] of sourceLevels.slice(0, 9).entries())
			levels[level] = listLevel(level, group, formatting, decode);
		catalog.abstractNums[id] = {
			id,
			levels,
			...(enabled(list, 'listsimple') && { singleLevel: true }),
		};
	}
	for (const group of overrides ? subgroups(overrides) : []) {
		const abstractNumId = listIds.get(control(group, 'listid') ?? NaN);
		const ls = control(group, 'ls');
		if (!abstractNumId || ls === undefined || instances.has(ls)) continue;
		const id = instances.size + 1;
		instances.set(ls, id);
		const levelOverrides: NonNullable<NumberingCatalog['nums'][string]['levelOverrides']> = {};
		for (const [level, part] of subgroups(group)
			.filter((part) => destination(part) === 'lfolevel')
			.slice(0, 9)
			.entries()) {
			const index = control(part, 'listoverrideformat') ?? level;
			if (index < 0 || index > 8) continue;
			const replacement = subgroups(part).find((child) => destination(child) === 'listlevel');
			const start = control(part, 'levelstartat');
			const valid = start !== undefined && start >= 0 && start <= 2147483647;
			if (valid || replacement)
				levelOverrides[index] = {
					...(valid && { startOverride: start }),
					...(replacement && { lvl: listLevel(index, replacement, formatting, decode) }),
				};
		}
		catalog.nums[id] = { id: String(id), abstractNumId, levelOverrides };
	}
	if (instances.size) model.numberingCatalog = catalog;
	return instances;
}
