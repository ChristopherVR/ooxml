// Pairs of edits to a macro workbook that Excel saved. The projects are changed with the VBA model,
// so Excel can open every file.
import { readFileSync } from 'node:fs';
import type JSZip from 'jszip';
import {
	OTHER_PROJECT,
	vbaPackageParts,
	type SignatureKind,
} from '../../opc/__fixtures__/vba-packages';
import { openZip } from '../../opc/zip-limits';
import type { MergeOverlapStep } from '../../text/merge-overlap';
import { readVbaProject, saveVbaProject } from '../../vba/index';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/load';
import { saveXlsx } from '../write/save';
import type { Session } from './merge-cases-fixtures';

type Edit = (bytes: Uint8Array) => Promise<Uint8Array>;
export interface MacroCase {
	name: string;
	start?: Edit;
	mine: Edit;
	theirs: Edit;
	/** The kinds of the steps to each overlap. */
	places: MergeOverlapStep['kind'][][];
	/** A stand-in for a project or signature, which Excel refuses to open. */
	isSynthetic?: boolean;
}

const RIBBON = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility';
const macroFile = () =>
	new Uint8Array(readFileSync(new URL('../../vba/__fixtures__/vba-excel.xlsm', import.meta.url)));
const all =
	(...edits: Edit[]): Edit =>
	async (bytes) => {
		let out = bytes;
		for (const edit of edits) out = await edit(out);
		return out;
	};
const inBook =
	(edit: (session: Session) => unknown): Edit =>
	async (bytes) => {
		const book = await loadXlsx(bytes);
		edit(createEditSession(book));
		return saveXlsx(book);
	};
const zipped =
	(edit: (zip: JSZip) => unknown): Edit =>
	async (bytes) => {
		const zip = await openZip(bytes);
		await edit(zip);
		return zip.generateAsync({ type: 'uint8array' });
	};
const replaceIn = async (zip: JSZip, item: string, from: string, to: string) =>
	zip.file(item, (await zip.file(item)!.async('string')).replace(from, to));

const cell = (row: number, text: string) => inBook((own) => own.setCellInput(0, row, 0, text));
const module =
	(text: string): Edit =>
	async (bytes) => {
		const read = await readVbaProject(bytes);
		if (read.status !== 'ok') throw new Error(read.status);
		read.project.setModuleCode(
			'Module1',
			`Public Function Which() As String\r\n    Which = "${text}"\r\nEnd Function`,
		);
		return (await saveVbaProject(bytes, read.project)).bytes;
	};
const ribbon = (label: string): Edit =>
	zipped(async (zip) => {
		const isNew = !zip.file('customUI/customUI.xml');
		zip.file(
			'customUI/customUI.xml',
			`<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"><ribbon><tabs><tab id="own" label="${label}"/></tabs></ribbon></customUI>`,
		);
		if (isNew)
			await replaceIn(
				zip,
				'_rels/.rels',
				'</Relationships>',
				`<Relationship Id="rId90" Type="${RIBBON}" Target="customUI/customUI.xml"/></Relationships>`,
			);
	});
/** Without the project, in a file that is still a macro workbook. */
const withoutProject: Edit = all(
	async (bytes) => saveXlsx(await loadXlsx(bytes), { vbaProject: null }),
	zipped((zip) =>
		replaceIn(
			zip,
			'[Content_Types].xml',
			'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
			'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
		),
	),
);
/** Another project with a signature of its own; neither is real. */
const signed = (kind: SignatureKind, project: Uint8Array): Edit =>
	zipped(async (zip) => {
		const parts = vbaPackageParts({
			mainPart: 'xl/workbook.xml',
			mainType: '',
			project,
			signatures: [kind],
		});
		for (const [name, data] of parts) if (/vbaProject/u.test(name)) zip.file(name, data);
		const own = (parts.get('[Content_Types].xml') as string).match(
			/<Override PartName="[^"]*Signature[^>]*>/gu,
		)!;
		await replaceIn(zip, '[Content_Types].xml', '</Types>', `${own.join('')}</Types>`);
	});
const secondSheet = inBook((own) => own.addSheet('Second'));

export const MACRO_CASES: MacroCase[] = [
	{
		name: 'macros-project',
		mine: module('mine'),
		theirs: module('theirs'),
		places: [['macros']],
	},
	{
		name: 'macros-ribbon-only',
		start: ribbon('Before'),
		mine: ribbon('Mine'),
		theirs: ribbon('Theirs'),
		places: [['ribbon']],
	},
	{
		name: 'macros-project-and-ribbon-apart',
		start: ribbon('Before'),
		mine: module('mine'),
		theirs: ribbon('Theirs'),
		places: [['macros']],
	},
	{
		name: 'macros-and-cells',
		mine: all(cell(3, 'My value'), module('mine')),
		theirs: all(cell(3, 'Their value'), module('theirs')),
		places: [['cell'], ['macros']],
	},
	{
		name: 'macros-removed-by-one',
		mine: withoutProject,
		theirs: cell(4, 'Theirs too'),
		places: [['macros']],
	},
	{
		name: 'macros-sheet-added-with-module',
		mine: secondSheet,
		theirs: module('theirs'),
		places: [['macros', 'sheet']],
	},
	{
		name: 'macros-signed',
		mine: signed('agile', OTHER_PROJECT),
		theirs: signed('v3', Uint8Array.of(...OTHER_PROJECT, 1)),
		places: [['macros']],
		isSynthetic: true,
	},
];

/** The files of a case, each with a cell of its own that must stay. */
export async function macroFiles({ start, mine, theirs }: MacroCase) {
	const base = start ? await start(macroFile()) : macroFile();
	return [
		base,
		await all(cell(60, 'only mine'), mine)(base),
		await all(cell(62, 'only theirs'), theirs)(base),
	] as const;
}

/** One version removed a sheet and left its module in the project; the other changed a cell. */
export async function detachedFiles() {
	const base = await secondSheet(macroFile());
	return [
		base,
		await inBook((own) => own.deleteSheet(1))(base),
		await cell(62, 'only theirs')(base),
	] as const;
}
/** The project of a signed file was changed without its signature. */
export async function staleFiles() {
	const base = await signed('agile', OTHER_PROJECT)(macroFile());
	const stale = zipped((zip) => zip.file('xl/vbaProject.bin', Uint8Array.of(...OTHER_PROJECT, 2)));
	return [base, await stale(base), await cell(62, 'only theirs')(base)] as const;
}
