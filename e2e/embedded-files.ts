import JSZip from 'jszip';

/** What a page that opens embedded files in an editor of its own gets with each request. */
interface OpenedFile {
	command: string;
	fileName: string;
	bytes: Uint8Array;
	update?: (bytes: Uint8Array) => Promise<void>;
}

/** Runs in the page before it loads: it takes every embedded file that an editor asks to open. */
export function takeEmbeddedFiles(): void {
	const opened: OpenedFile[] = [];
	Object.assign(window, { openedFiles: opened });
	window.addEventListener('file-command', (event) => {
		const { detail } = event as CustomEvent<OpenedFile>;
		if (detail.command !== 'openEmbeddedDocument') return;
		opened.push(detail);
		event.preventDefault();
	});
}

/** Runs in the page: the name of each file that was opened, and whether an edit can be stored. */
export const openedFiles = () =>
	(window as unknown as { openedFiles: OpenedFile[] }).openedFiles.map(({ fileName, update }) => ({
		fileName,
		editable: Boolean(update),
	}));

/** Runs in the page: what the last opened file holds. */
export const lastOpenedFile = () =>
	Array.from((window as unknown as { openedFiles: OpenedFile[] }).openedFiles.at(-1)!.bytes);

/** Runs in the page: stores an edited file, as the page's own editor does when it is saved. */
export const storeEdit = (bytes: number[]) =>
	(window as unknown as { openedFiles: OpenedFile[] }).openedFiles.at(-1)!.update!(
		new Uint8Array(bytes),
	);

const SHEET = 'xl/worksheets/sheet1.xml';

/** A new worksheet object with `text` in its first cell. */
export async function withFirstCell(workbook: number[], text: string): Promise<number[]> {
	const zip = await JSZip.loadAsync(new Uint8Array(workbook));
	const xml = await zip.file(SHEET)!.async('string');
	const cell = `<c r="A1" t="inlineStr"><is><t>${text}</t></is></c>`;
	const edited = xml.replace('<sheetData/>', `<sheetData><row r="1">${cell}</row></sheetData>`);
	if (edited === xml) throw new Error('The worksheet is not empty');
	zip.file(SHEET, edited);
	return Array.from(await zip.generateAsync({ type: 'uint8array' }));
}

/** The text in each worksheet that `file` embeds; an empty string for an empty one. */
export async function embeddedCells(file: Uint8Array | number[]): Promise<string[]> {
	const zip = await JSZip.loadAsync(new Uint8Array(file));
	return Promise.all(
		zip.file(/\/embeddings\/[^/]+\.xlsx$/u).map(async (part) => {
			const workbook = await JSZip.loadAsync(await part.async('uint8array'));
			const texts = await Promise.all(
				[SHEET, 'xl/sharedStrings.xml'].map((name) => workbook.file(name)?.async('string') ?? ''),
			);
			return [...texts.join('').matchAll(/<t[^>]*>([^<]*)<\/t>/gu)].map(([, t]) => t).join(' ');
		}),
	);
}
