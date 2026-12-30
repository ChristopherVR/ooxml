// Imported files keep their originals. Only a reviewed, native Office copy enters the library.
// The caller loads this module on demand so the format readers stay off the Home path.
import { importType } from './convert-import-types.js';
import { suiteErrorMessage } from './errors.js';

const MiB = 1024 * 1024;
class ConversionError extends Error {}

function checkFormat(matches) {
	if (!matches)
		throw new ConversionError(
			'This file does not match its extension. Check the file type and keep the original.',
		);
}

// Keep the dialog short even when a reader reports a warning for each cell or object.
function notices(warnings) {
	const seen = new Set();
	for (const warning of warnings) {
		if (seen.size >= 8) {
			seen.add('More conversion warnings were omitted. Check the copy against the original.');
			break;
		}
		const fallback = 'Some details may be missing. Check the copy against the original.';
		if (typeof warning !== 'string' || warning.length > 512) {
			seen.add(fallback);
			continue;
		}
		// Legacy Word notices can span several sentences and exceed the error panel's limit.
		const lines = warning.length > 240 ? warning.split(/(?<=\. )/u) : [warning];
		seen.add(lines.map((line) => suiteErrorMessage(new Error(line), fallback)).join(' '));
	}
	return [...seen];
}

async function wordCopy(type, bytes) {
	const { detectDocumentFormat, loadDocument } = await import('ooxml-core/docx/load');
	checkFormat(detectDocumentFormat(bytes) === type);
	const loaded = await loadDocument(bytes);
	const warnings = loaded.model.warnings;
	// A legacy DOC's ordinary save writes the original binary format. Only the reader's
	// explicit conversion can carry the VBA project, and then only as a macro-enabled file.
	if (loaded.convertedVbaPackage) {
		if (loaded.packageExtension !== 'docm' || !loaded.vba?.trusted || loaded.vba.suspicious)
			throw new ConversionError(
				'The Word macros could not be carried into a separate copy. Keep the original file.',
			);
		return { app: 'Word', extension: 'docm', warnings, bytes: loaded.convertedVbaPackage() };
	}
	return { app: 'Word', extension: 'docx', warnings, bytes: await loaded.saveDocx() };
}

async function pdfCopy(bytes, range, signal) {
	const { isPdf, openPdf } = await import('ooxml-core/pdf');
	checkFormat(isPdf(bytes));
	// maxPages stops the reader at that many pages. Inspect one more to refuse a partial copy.
	const maxPages = 250;
	const limits = { maxPages: maxPages + 1, maxObjectBytes: 64 * MiB, deadline: Date.now() + 30000 };
	const { pageCount, encrypted } = await openPdf(bytes, { limits });
	if (encrypted) throw new ConversionError('Choose an unprotected PDF to make a Word copy.');
	if (pageCount > maxPages)
		throw new ConversionError('Choose a PDF with 250 pages or fewer to make a Word copy.');
	const from = range?.from ?? 1;
	const to = range?.to ?? pageCount;
	if (!Number.isInteger(from) || !Number.isInteger(to) || from < 1 || to > pageCount || from > to)
		throw new ConversionError('Choose a valid page range within the PDF.');
	const { convertPdf } = await import('ooxml-core/docx/pdf-convert');
	const {
		docx,
		warnings: original,
		report,
	} = await convertPdf(bytes, {
		limits,
		pages: { from, to },
		signal,
	});
	const scans = report.pages.filter((page) => page.scanned).map((page) => page.index + 1);
	// Give the affected page numbers in place of the reader's generic scan notice.
	const warnings = original.filter(
		(note) => !scans.length || note !== 'Some pages are scans; see the per-page notes.',
	);
	if (scans.length) {
		const label = scans.length === 1 ? 'scan on page' : 'scans on pages';
		const pages =
			scans.slice(0, 12).join(', ') +
			(scans.length > 12 ? ' and ' + (scans.length - 12) + ' more' : '');
		warnings.unshift(
			`Check the ${label} ${pages}. Scanned pages without a text layer stay as pictures.`,
		);
	}
	// Bound the notes for each page separately. A run of scans must never hide later losses.
	const pages = report.pages
		.filter((page) => page.notes.length)
		.map((page) => ({
			number: page.index + 1,
			notes: notices(page.notes),
		}));
	const pdf = { from, to, count: pageCount, pages };
	return { app: 'Word', extension: 'docx', warnings, bytes: docx, pdf };
}

async function textWorkbook(type, name, bytes) {
	const { csvToWorkbook, decodeText, parseCsv, sheetNameFromFileName, GET_DATA_MAX_COLUMNS } =
		await import('ooxml-core/xlsx/load');
	// The text reader does not apply workbook package limits. Check the fields with the
	// same CSV parser before constructing cells, including for quoted multiline values.
	const text = decodeText(bytes);
	const options = type === 'tsv' ? { delimiter: '\t' } : {};
	try {
		const rows = parseCsv(text, { ...options, maxRows: 100000, maxColumns: GET_DATA_MAX_COLUMNS });
		let cells = 0;
		for (const row of rows) {
			cells += row.length;
			if (cells > 250000)
				throw new ConversionError('Choose a CSV or TSV file with at most 250,000 fields.');
			if (row.some((value) => value.length > 32767))
				throw new ConversionError(
					'A field is too long for an Excel cell. Shorten it and try again.',
				);
		}
	} catch (error) {
		if (error instanceof RangeError)
			throw new ConversionError(
				'Choose a CSV or TSV file with at most 100,000 rows and 16,384 columns.',
			);
		throw error;
	}
	return csvToWorkbook(text, {
		...options,
		sheetName: sheetNameFromFileName(name),
		formulas: false,
		conversions: { leadingZeros: false, longNumbers: false, scientific: false, letterDates: false },
	});
}

async function excelCopy(type, name, bytes) {
	const text = type === 'csv' || type === 'tsv';
	if (text && bytes.length > 4 * MiB)
		throw new ConversionError('Choose a CSV or TSV file up to 4 MB.');
	const { detectWorkbookFormat, loadWorkbook } = await import('ooxml-core/xlsx/load');
	checkFormat(detectWorkbookFormat(bytes, name) === (type === 'tsv' ? 'csv' : type));
	const workbook = text
		? await textWorkbook(type, name, bytes)
		: await loadWorkbook(bytes, { fileName: name });
	const { saveXlsx, xlsxSaveExtension } = await import('ooxml-core/xlsx');
	const notice = text
		? 'Formulas stay as text. Check dates and numbers in the workbook before using them.'
		: 'OpenDocument features and formulas may look or work differently in Excel.';
	return {
		app: 'Excel',
		extension: xlsxSaveExtension(workbook),
		warnings: [notice, ...workbook.warnings],
		bytes: await saveXlsx(workbook),
	};
}

async function presentationCopy(type, bytes) {
	const { PptxHandler, detectFileFormat, createArrayBufferCopy } = await import('ooxml-core/pptx');
	const legacy = type === 'ppt';
	checkFormat(detectFileFormat(bytes).format === (legacy ? 'ole' : 'zip'));
	const handler = new PptxHandler();
	try {
		const data = await handler.load(createArrayBufferCopy(bytes));
		const warnings = data.warnings ?? [];
		if (!legacy) checkFormat(warnings.some(({ code }) => code === 'ODP_TEXT_ONLY_IMPORT'));
		const notes = warnings.map(({ message }) => message);
		if (legacy)
			notes.unshift(
				'Check slide layouts, effects and embedded objects in the copy. Macros stay in the original file.',
			);
		return {
			app: 'PowerPoint',
			extension: 'pptx',
			warnings: notes,
			bytes: await handler.save(data.slides, { outputFormat: 'pptx' }),
		};
	} finally {
		handler.dispose();
	}
}

async function readCopy(type, name, bytes, range, signal) {
	if (type === 'pdf') return pdfCopy(bytes, range, signal);
	if (type === 'ppt' || type === 'odp') return presentationCopy(type, bytes);
	if (['csv', 'tsv', 'ods', 'fods'].includes(type)) return excelCopy(type, name, bytes);
	return wordCopy(type, bytes);
}

async function prepare(type, name, bytes, range, signal) {
	let copy;
	try {
		copy = await readCopy(type, name, bytes, range, signal);
	} catch (error) {
		if (error instanceof ConversionError) throw error;
		if (error?.code === 'password-required' || error?.isEncrypted)
			throw new ConversionError('Choose an unprotected file to import a copy.');
		if (type === 'odp')
			throw new ConversionError(
				'Only OpenDocument presentations with simple text frames can be converted. Keep the original file.',
			);
		throw new ConversionError(
			`Office could not convert this ${type.toUpperCase()} file. Check its format and keep the original.`,
		);
	}
	if (copy.bytes.length > 32 * MiB)
		throw new ConversionError('The converted copy exceeds 32 MB. Try a smaller file.');
	let base = name.slice(0, name.lastIndexOf('.'));
	const { pdf, app } = copy;
	if (pdf && (pdf.from > 1 || pdf.to < pdf.count))
		base += pdf.from === pdf.to ? ' (page ' + pdf.from + ')' : ` (pages ${pdf.from}-${pdf.to})`;
	return {
		name: base + '.' + copy.extension,
		bytes: copy.bytes,
		warnings: notices(copy.warnings),
		pdf,
		app,
	};
}

/** Only the reviewed copy is used for preview and storage. Selecting a PDF range runs
 * the converter on those pages, including its layout and cross-reference checks. */
export async function convertImport(name, bytes, confirmCopy) {
	const type = importType(name);
	if (!type || !bytes.length) throw new ConversionError('Choose a supported, non-empty file.');
	let copy = await prepare(type, name, bytes);
	const pdf = copy.pdf && {
		...copy.pdf,
		async select(from, to, signal) {
			const next = await prepare(type, name, bytes, { from, to }, signal);
			signal?.throwIfAborted();
			copy = next;
			return { name: copy.name, warnings: copy.warnings, pdf: copy.pdf };
		},
	};
	if (!(await confirmCopy(name, copy.name, copy.warnings, copy.app, () => copy.bytes, pdf))) return;
	return { name: copy.name, bytes: copy.bytes, warnings: copy.warnings };
}
