import { PptxHandler } from '../PptxHandler';
import type { PptxElement } from '../types/elements';
import { chartSnapshot, tableSnapshot } from './slide-data';

interface SlideText {
	id: string;
	type: PptxElement['type'];
	text: string;
	runs?: { runIndex: number; text: string }[] | undefined;
	chart?: ReturnType<typeof chartSnapshot>;
	table?: ReturnType<typeof tableSnapshot>;
}

function inspectElement(element: PptxElement, includeData: boolean): SlideText[] {
	const { id, type } = element;
	if (includeData && type === 'chart' && element.chartData)
		return [
			{ id, type, text: element.chartData.title ?? '', chart: chartSnapshot(element.chartData) },
		];
	if (includeData && type === 'table' && element.tableData)
		return [{ id, type, text: '', table: tableSnapshot(element.tableData) }];
	if (!('text' in element || 'textSegments' in element)) return [];
	return [
		{
			id,
			type,
			text: element.text ?? element.textSegments?.map((segment) => segment.text).join('') ?? '',
			runs: element.textSegments?.map((segment, runIndex) => ({ runIndex, text: segment.text })),
		},
	];
}

/** Text runs and optional bounded data from top-level elements. Never include media or notes. */
export async function inspectPresentationText(
	bytes: Uint8Array,
	{ includeData = false, omitHidden = false }: { includeData?: boolean; omitHidden?: boolean } = {},
) {
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(bytes).buffer, { eagerDecodeImages: false });
		let hidden = 0;
		let truncated = 0;
		const slides = data.slides.flatMap((slide, index) => {
			if (omitHidden && slide.hidden) {
				hidden++;
				return [];
			}
			const elements = slide.elements.flatMap((element) => {
				if (omitHidden && element.hidden) {
					hidden++;
					return [];
				}
				return inspectElement(element, includeData);
			});
			truncated += elements.filter((e) => e.chart?.truncated || e.table?.truncated).length;
			return [{ index, elements }];
		});
		const omitted = [
			hidden && 'Hidden slides or objects were left out.',
			truncated && 'Some chart or table data was shortened. Check the truncated flags.',
		]
			.filter(Boolean)
			.join(' ');
		return { slides, ...(omitted && { omitted }) };
	} finally {
		handler.dispose();
	}
}

/** Change one existing run and preserve all other runs, styles and document parts. */
export async function setPresentationRunText(
	bytes: Uint8Array,
	slideIndex: number,
	elementId: string,
	runIndex: number,
	text: string,
) {
	if (
		!Number.isSafeInteger(slideIndex) ||
		slideIndex < 0 ||
		!Number.isSafeInteger(runIndex) ||
		runIndex < 0
	)
		throw new Error('Invalid slide or run index');
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(bytes).buffer);
		if (handler.requiresPresentationCopy() || handler.getVbaDescriptor()?.suspicious)
			throw new Error(
				'Save a separate copy to protect the original presentation’s macros or signatures.',
			);
		const element = data.slides[slideIndex]?.elements.find((item) => item.id === elementId);
		if (!element || !('textSegments' in element) || !element.textSegments?.[runIndex])
			throw new Error('Only existing top-level text runs can be edited');
		if (element.textSegments[runIndex].fieldType || element.textSegments[runIndex].equationXml)
			throw new Error('Fields and equations must be edited in the presentation editor');
		element.textSegments[runIndex].text = text;
		element.text = element.textSegments.map((segment) => segment.text).join('');
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

export type { PresentationOutlineSlide } from './presentation-outline';

/** Opening an existing deck needs no outline builder. Load it on the first draft. */
export const createPresentationFromOutline: typeof import('./presentation-outline').createPresentationFromOutline =
	async (...args) => {
		const { createPresentationFromOutline: create } = await import('./presentation-outline');
		return create(...args);
	};

/** The slides that deck will have: a long list or table takes several (`outline/plan.ts`). */
export const planPresentation = async (
	...args: Parameters<typeof import('./presentation-outline').planPresentation>
) => (await import('./presentation-outline')).planPresentation(...args);
