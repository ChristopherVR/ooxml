// The binary codecs and their exclusive-run checks live in ole2. Bind only plain
// main-story paragraphs to their original character positions. A table, field or
// comment elsewhere must never make a repeated paragraph match the wrong text.
import type { DocDocument, ParsedDocParagraph } from '@christophervr/ole2/doc-document';
import type { DocBlock } from '@christophervr/ole2/doc-model-types';
import { fitsLegacyText, preserveLegacyStorages } from '../../../vba/legacy-preservation';
import {
	readOleDocParagraphs,
	tryWriteOleDocParagraphEdit,
} from '@christophervr/ole2/ole-document-doc-editor';
import type { DocumentModel, TextRun } from '../../model';
import { LegacyDocError } from './error';

const refuse = (message: string) =>
	new LegacyDocError(`${message} Use saveDocx to save a converted copy with these changes.`);

const unsupported = () => refuse('This change cannot be preserved in the original .doc format.');

function serialize(value: unknown): string {
	return JSON.stringify(value, (_, item: unknown) => {
		if (item instanceof Map) return { entries: [...item] };
		if (item instanceof Set) return { values: [...item] };
		return item;
	});
}

/** Everything except the direct properties that the binary writer may replace. */
function shape({ warnings: _warnings, ...model }: DocumentModel): string {
	return serialize({
		...model,
		blocks: model.blocks.map((block) => {
			if (block.type !== 'paragraph') return block;
			const { align: _align, runs, ...rest } = block;
			return {
				...rest,
				runs: runs.map(
					({
						text: _text,
						bold: _bold,
						italic: _italic,
						fontSize: _size,
						underline: _underline,
						underlineStyle: _style,
						...other
					}) => other,
				),
			};
		}),
	});
}

function direct(run: TextRun) {
	const { text, bold, italic, fontSize, underline, underlineStyle } = run;
	return { text, bold, italic, fontSize, underline, underlineStyle };
}

type Run = ReturnType<typeof direct>;

function formatChanged(a: Run, b: Run): boolean {
	return (
		a.bold !== b.bold ||
		a.italic !== b.italic ||
		a.fontSize !== b.fontSize ||
		a.underline !== b.underline ||
		a.underlineStyle !== b.underlineStyle
	);
}

function formatRun(paragraph: ParsedDocParagraph, cp: number, from: Run, to: Run): void {
	// Each assignment expires previous handles. Resolve the same span again for the next one.
	const current = () => {
		const run = paragraph.runs.find(
			(r) => r.cpStart === cp && r.cpEnd === cp + from.text.length && r.text === from.text,
		);
		if (!run) throw unsupported();
		return run;
	};
	if (from.bold !== to.bold) {
		if (to.bold === undefined) throw unsupported();
		current().directBold = to.bold;
	}
	if (from.italic !== to.italic) {
		if (to.italic === undefined) throw unsupported();
		current().directItalic = to.italic;
	}
	if (from.fontSize !== to.fontSize) {
		if (to.fontSize === undefined) throw unsupported();
		current().directFontSizePoints = to.fontSize;
	}
	if (from.underline !== to.underline || from.underlineStyle !== to.underlineStyle) {
		if (
			to.underline === undefined ||
			(to.underlineStyle && to.underlineStyle !== 'double' && to.underlineStyle !== 'single') ||
			(!to.underline && to.underlineStyle)
		)
			throw unsupported();
		current().directUnderline = !to.underline ? 'none' : (to.underlineStyle ?? 'single');
	}
}

function sourcePositions(paragraphs: readonly string[]) {
	const starts = new Map<number, number>();
	let cp = 0;
	for (const [i, text] of paragraphs.entries()) {
		starts.set(cp, i);
		cp += text.length + 1;
	}
	return starts;
}

export function binaryDocSaver(
	original: Uint8Array,
	model: DocumentModel,
	blocks?: readonly DocBlock[],
) {
	const initialShape = shape(model);
	const filePara = readOleDocParagraphs(original) ?? [];
	const starts = sourcePositions(filePara);
	const aligned = blocks
		? blocks.length === model.blocks.length
		: model.blocks.length === filePara.length && model.blocks.every((b) => b.type === 'paragraph');
	const before = model.blocks.map((block, i) => {
		if (block.type !== 'paragraph') return undefined;
		const source = blocks?.[i];
		const plain =
			source?.type === 'paragraph' && source.inlines.every((item) => item.type === 'text');
		const index = !aligned
			? undefined
			: plain
				? starts.get(source.cpStart)
				: blocks
					? undefined
					: i;
		const runs = block.runs.map(direct);
		const text = runs.map((run) => run.text).join('');
		return {
			index: index !== undefined && filePara[index] === text ? index : undefined,
			cp: plain ? source.cpStart : undefined,
			rtl: plain && !!source.props.bidi,
			align: block.align,
			runs,
		};
	});

	return async (next: DocumentModel = model): Promise<Uint8Array> => {
		if (shape(next) !== initialShape) throw unsupported();
		const now = next.blocks.map((block) =>
			block.type === 'paragraph'
				? { align: block.align, runs: block.runs.map(direct) }
				: { align: undefined, runs: [] },
		);
		// The document class brings every .doc editor, so it is loaded by the first save that needs it.
		const reformatted = before.some(
			(source, i) =>
				source &&
				(source.align !== now[i]!.align ||
					source.runs.some((run, j) => formatChanged(run, now[i]!.runs[j]!))),
		);
		const { DocDocument } = reformatted
			? await import('@christophervr/ole2/doc-document')
			: { DocDocument: undefined };
		const edits: { index: number; text: string; mixed: boolean }[] = [];
		let formatted: DocDocument | undefined;
		try {
			for (const [i, originalBlock] of before.entries()) {
				if (!originalBlock) continue;
				const { index, cp, rtl, align, runs } = originalBlock;
				const block = now[i]!;
				const values = block.runs;
				const textChanged = values.some((r, j) => r.text !== runs[j]!.text);
				const format = values.some((r, j) => formatChanged(runs[j]!, r));
				if (!textChanged && !format && block.align === align) continue;
				if (index === undefined) throw unsupported();
				if (format || block.align !== align) {
					if (!DocDocument) throw unsupported();
					formatted ??= new DocDocument(original);
					const paragraph = formatted.paragraphs[index];
					if (!paragraph || cp === undefined || paragraph.text !== filePara[index])
						throw unsupported();
					if (block.align !== align) {
						if (!block.align) throw unsupported();
						paragraph.directAlignment =
							block.align === 'center' || block.align === 'justify'
								? block.align
								: (block.align === 'right') === rtl
									? 'start'
									: 'end';
					}
					let offset = cp;
					for (const [j, run] of runs.entries()) {
						const value = values[j]!;
						if (formatChanged(run, value)) formatRun(paragraph, offset, run, value);
						offset += run.text.length;
					}
				}
				if (!textChanged) continue;
				const text = values.map((r) => r.text).join('');
				if (/[\r\n]/u.test(text))
					throw refuse('Adding line breaks in .doc paragraphs is unsupported.');
				const mixed = runs.length !== 1;
				if (mixed && values.some((r, j) => !fitsLegacyText(runs[j]!.text, r.text)))
					throw refuse('A mixed-format .doc edit must preserve each run length.');
				if (!mixed && /[\u0000-\u0008\u000b-\u001f\u007f\ufffc\ud800-\udfff]/u.test(text))
					throw unsupported();
				edits.push({ index, text, mixed });
			}
			// Apply formatting at original offsets before text edits can change those offsets.
			let output = formatted?.serialize() ?? original;
			for (const edit of edits) {
				const result = tryWriteOleDocParagraphEdit(output, edit.index, edit.text);
				if (result.status !== 'edited' || (edit.mixed && result.strategy !== 'preserved-runs'))
					throw unsupported();
				output = result.bytes;
			}
			if (output === original) return original.slice();
			preserveLegacyStorages(original, output, ['worddocument', '0table', '1table']);
			return output;
		} catch (error) {
			if (error instanceof LegacyDocError) throw error;
			throw unsupported();
		}
	};
}
