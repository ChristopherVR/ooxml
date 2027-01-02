// A drawing that is pasted as itself: a shape, group, text box, chart or linked picture taken from its model alone,
// with nothing that names a part, a relationship or an id of where it was copied. The writers build
// it as a new drawing on save, so what they cannot build without losing some of it is no copy.
import { chartIssuesLostOnWrite } from '../chart/lost-on-write';
import { isPendingChartPicture } from '../chart/edit/picture';
import { CHART_POINTS_LIMITED } from '../chart/point-limit';
import { chartSpacePictureIds } from '../chart/picture-parts';
import { GlossaryCopy, withLink, type GlossaryCopyOptions } from './glossary-copy';
import type { DocxChart } from './chart-model';
import { isDrawingObject, nestsDrawingObjects } from './drawing-stories';
import type { InlineImage, TextBoxContent } from './inline-model';
import { isModelledDrawing } from './placeholder-drawing';
import { createDocument, type Block, type TextRun } from './model';
import { acceptAllRevisions, listRevisions } from './revision-commands';
import type { ShapeSpec } from './shape-model';

export interface DrawingCopyOptions extends GlossaryCopyOptions {
	/** A picture in a text box as the document can show and save it; undefined when it cannot. */
	picture(image: InlineImage): InlineImage | undefined;
	/** The document's list for one of where the copy comes from; undefined when it has none. */
	list?(numId: number): number | undefined;
	/** The id of a tracked change in the copy. */
	revision?(id: string): string;
	/** The document's comment for one of where the copy comes from; undefined when it has none. */
	comment?(id: string): string | undefined;
}

/** Groups in one another: more than any drawing has. */
const MAX_GROUPS = 32;

/** Whether the writers have all of a shape's own look, which a text box must be asked for apart. */
const isWritten = (shape: ShapeSpec) =>
	shape.editable === true && !shape.legacyVml && !shape.vmlPaths && !shape.textPath;

/** Whether the text of a shape is written from its paragraphs: WordArt without any is not. */
const hasOwnText = (content: TextBoxContent | undefined) =>
	!content?.wordArt || content.blocks.length > 0;

function isWritableGroup({ groupChildren, sourceOnly }: ShapeSpec, depth = 0): boolean {
	return (
		!sourceOnly &&
		depth < MAX_GROUPS &&
		!!groupChildren?.length &&
		groupChildren.every(
			({ shape, textBoxContent }) =>
				shape &&
				hasOwnText(textBoxContent) &&
				(shape.groupChildren ? isWritableGroup(shape, depth + 1) : isWritten(shape)),
		)
	);
}

/** Whether a new drawing says all that is known of the shape or text box `image`. */
function isWritableShape(image: InlineImage): boolean {
	const { shape, textBoxContent, textBoxEditable } = image;
	if (!shape || image.vmlFloat || image.vmlPicture || image.horizontalRule) return false;
	// A canvas would come back as a group.
	if (shape.lockedCanvas || image.unsupported === 'Drawing canvas') return false;
	if (shape.groupChildren) return isWritableGroup(shape);
	// The writer of simple text boxes knows WordArt, and the frame that Insert > Text Box draws.
	if (textBoxEditable && (textBoxContent?.wordArt || shape.textBoxFrame === undefined)) return true;
	return (isWritten(shape) || shape.textBoxFrame === true) && hasOwnText(textBoxContent);
}

/**
 * The text of a box on its own: a copy is not the next box of the chain it was taken from. The look
 * of WordArt made in Word is in its paragraphs; `ownWordArt` has a writer that needs its style.
 */
function story(
	{ link: _chain, wordArt, ...text }: TextBoxContent,
	ownWordArt = false,
): TextBoxContent | undefined {
	if (!text.blocks.length && !wordArt) return undefined;
	const content = { ...text, ...(ownWordArt && wordArt && { wordArt }) };
	const model = { ...createDocument(), blocks: content.blocks };
	const blocks = listRevisions(model).length ? acceptAllRevisions(model).blocks : content.blocks;
	// `wps:bodyPr` without an anchor is at the top; new shapes are written centred.
	return { ...content, blocks, anchor: content.anchor ?? 't' };
}

function groupStories(shape: ShapeSpec): ShapeSpec {
	if (!shape.groupChildren) return shape;
	return {
		...shape,
		groupChildren: shape.groupChildren.map((member) => {
			if (!member.shape) return member;
			const { textBoxContent, ...rest } = member;
			const content = textBoxContent && story(textBoxContent);
			return {
				...rest,
				shape: groupStories(member.shape),
				...(content && { textBoxContent: content }),
			};
		}),
	};
}

/** The chart with parts of its own to come, when nothing in its parts would be left behind. */
function chartCopy(chart: DocxChart): DocxChart | undefined {
	const { relId: _rel, partName: _part, workbookPartName: _book, id: _id, ...rest } = chart;
	const issues = chart.issues ?? [];
	// The points that were not read are in the part of the chart alone.
	if (chartIssuesLostOnWrite(issues).length || chart.userShapes?.length) return undefined;
	if (issues.some(({ code }) => code === CHART_POINTS_LIMITED)) return undefined;
	if (chart.chartExSpace) return rest;
	if (!chart.chartSpace) return undefined;
	const { externalDataRelId: _data, userShapesRelId, ...chartSpace } = chart.chartSpace;
	if (userShapesRelId || !chartSpacePictureIds(chartSpace).every(isPendingChartPicture))
		return undefined;
	return { ...rest, chartSpace };
}

/** Whether the frame of a linked picture shows an image of the file it was read from. */
const framedByImage = ({ effects, frameFill, outline }: InlineImage): boolean =>
	/\br:(?:embed|link)=|"kind":"picture"/.test(JSON.stringify([effects, frameFill, outline]));

/** The drawing without what names its place in the file; undefined when it is no copy. */
function own(image: InlineImage): InlineImage | undefined {
	const { drawingId: _id, relId: _rel, partName: _part, ...rest } = image;
	const base = { ...rest, relId: '', partName: '' };
	if (image.chart) {
		const chart = chartCopy(image.chart);
		return chart && { ...base, chart };
	}
	if (image.linkedPicture) return framedByImage(image) ? undefined : base;
	if (image.diagram || image.legacyInk || !isWritableShape(image)) return undefined;
	const { textBoxContent, ...frame } = base;
	const content = textBoxContent && story(textBoxContent, image.textBoxEditable);
	return {
		...frame,
		shape: groupStories(image.shape!),
		...(content && { textBoxContent: content }),
	};
}

/** Copies the blocks of a story; `onLost` is told of a drawing or picture that is left out. */
function copyWith(
	blocks: readonly Block[],
	prefix: string,
	options: DrawingCopyOptions,
	isStory: boolean,
	onLost: () => void,
): Block[] {
	const copyRun = (run: TextRun): TextRun | undefined => {
		const { commentIds, noteReference, link, image: held, ...rest } = run;
		if (noteReference) return undefined;
		for (const key of ['revision', 'formatRevision', 'insertion'] as const) {
			const change = rest[key];
			if (change && options.revision) change.id = options.revision(change.id);
		}
		const comments = commentIds?.flatMap((id) => options.comment?.(id) ?? []);
		const made = withLink(comments?.length ? { ...rest, commentIds: comments } : rest, link);
		if (!held) return made;
		const image =
			isStory && isDrawingObject(held)
				? undefined
				: isModelledDrawing(held)
					? own(held)
					: options.picture(held);
		if (image) return { ...made, image };
		onLost();
		return made;
	};
	const copy = new GlossaryCopy(prefix, options, options.list);
	const source = structuredClone(blocks) as Block[];
	return isStory ? copy.story(source, copyRun) : copy.blocks(source, copyRun);
}

/**
 * A copy of the shape, text box, chart or linked picture `image`, for a document it may not come from; undefined
 * when saving could not write it whole. `prefix` starts the ids of the paragraphs in it.
 */
export function drawingCopy(
	image: InlineImage,
	prefix: string,
	options: DrawingCopyOptions,
): InlineImage | undefined {
	if (nestsDrawingObjects(image)) return undefined;
	let whole = true;
	const holder: Block = { type: 'paragraph', id: '', runs: [{ text: '', image }] };
	const [copy] = copyWith([holder], prefix, options, false, () => (whole = false));
	return whole && copy?.type === 'paragraph' ? copy.runs[0]?.image : undefined;
}

/**
 * A copy of the text of a note, for a document it may not come from: every paragraph has an id that
 * begins with `prefix`, and what saving could not write is left out, which `onLost` is told.
 */
export const storyCopy = (
	blocks: readonly Block[],
	prefix: string,
	options: DrawingCopyOptions,
	onLost: () => void = () => {},
): Block[] => copyWith(blocks, prefix, options, true, onLost);
