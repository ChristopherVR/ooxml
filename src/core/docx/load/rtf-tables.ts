import type { DocumentModel, ParagraphFormatting, RunFormatting } from '../model';
import type { NumberingCatalog, NumberingLevelDefinition } from '../numbering-model';
import { groupText, subgroups, type RtfFormatting } from './rtf-format';
import { control, destination, type RtfGroup } from './rtf-syntax';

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
		const name = decode(groupText(group)).split(';')[0]?.trim() || id;
		const parent = ids.get(control(group, 'sbasedon') ?? -1);
		const meta = {
			id,
			name,
			customStyle: id !== 'Normal',
			...(parent && parent !== id && { basedOn: parent }),
		};
		const run: RunFormatting = {};
		const para: ParagraphFormatting = {};
		for (const item of group.items) if (item.kind === 'control') formatting.apply(item, run, para);
		model.characterStyles!.styles[id] = { ...meta, type, formatting: run };
		if (type === 'paragraph')
			model.paragraphStyles!.styles[id] = {
				...meta,
				...(id === 'Normal' && { isDefault: true }),
				formatting: para,
			};
	}
	return { paragraph, character };
}

const NUMBER_FORMATS: Readonly<Record<number, NumberingLevelDefinition['numFmt']>> = {
	0: 'decimal',
	1: 'upperRoman',
	2: 'lowerRoman',
	3: 'upperLetter',
	4: 'lowerLetter',
	22: 'decimalZero',
	23: 'bullet',
	255: 'none',
};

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
		for (const [level, group] of sourceLevels.slice(0, 9).entries()) {
			const numFmt = NUMBER_FORMATS[control(group, 'levelnfc') ?? 0] ?? 'decimal';
			const text = subgroups(group).find((part) => destination(part) === 'leveltext');
			const raw = text ? groupText(text) : '';
			const value = raw.slice(1, 1 + raw.charCodeAt(0));
			const lvlText =
				numFmt === 'bullet'
					? '\u2022'
					: value
							.split(/([\x00-\x08])/)
							.map((chunk) =>
								/^[\x00-\x08]$/.test(chunk) ? `%${chunk.charCodeAt(0) + 1}` : decode(chunk),
							)
							.join('') || `%${level + 1}.`;
			const fontFamily = formatting.fonts.get(control(group, 'f') ?? -1);
			const para: ParagraphFormatting = {};
			for (const item of group.items) if (item.kind === 'control') formatting.apply(item, {}, para);
			levels[level] = {
				level,
				numFmt,
				lvlText,
				start: Math.max(0, Math.min(2147483647, control(group, 'levelstartat') ?? 1)),
				...(numFmt !== 'bullet' && fontFamily && { markerFormat: { fontFamily } }),
				...(para.indentLeftTwips !== undefined && { indentLeftTwips: para.indentLeftTwips }),
				...(para.hangingTwips !== undefined && { hangingTwips: para.hangingTwips }),
				suffix:
					control(group, 'levelfollow') === 2
						? 'none'
						: control(group, 'levelfollow') === 1
							? 'space'
							: 'tab',
			};
		}
		catalog.abstractNums[id] = { id, levels };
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
			const start = control(part, 'levelstartat');
			if (start !== undefined && start >= 0 && start <= 2147483647)
				levelOverrides[level] = { startOverride: start };
		}
		catalog.nums[id] = { id: String(id), abstractNumId, levelOverrides };
	}
	if (instances.size) model.numberingCatalog = catalog;
	return instances;
}
