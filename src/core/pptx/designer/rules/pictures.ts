/**
 * Ideas for a slide with one to four pictures, with or without text: one picture behind
 * everything, half a slide of pictures, a strip above the text, and a grid.
 *
 * @module pptx/designer/rules/pictures
 */
import type { PptxThemeColorRef } from '../../core/types';
import { pictureAspect } from '../build';
import type { DesignPicture, SlideFacts } from '../facts';
import type { DesignBox, DesignDecoration, DesignPlacement, DesignPlan } from '../types';
import { pageFrames, pageOf, plainFrame } from './frames';

/** How much of a picture of proportion `aspect` a crop to `box` takes away, 0 to 1. */
function cropLoss(aspect: number, box: { width: number; height: number }): number {
	const wanted = box.width / box.height;
	return 1 - Math.min(wanted / aspect, aspect / wanted);
}

/** The box cut into one cell for each picture, in the rows that crop pictures of `aspect` least. */
function cells(count: number, box: DesignBox, gap: number, aspect: number): DesignBox[] {
	const grids = [1, 2, count]
		.filter((rows) => count % rows === 0)
		.map((rows) => {
			const columns = count / rows;
			const width = (box.width - gap * (columns - 1)) / columns;
			const height = (box.height - gap * (rows - 1)) / rows;
			return { columns, width, height, loss: cropLoss(aspect, { width, height }) };
		});
	const { columns, width, height } = grids.reduce((best, grid) =>
		grid.loss < best.loss ? grid : best,
	);
	return Array.from({ length: count }, (_, index) => ({
		x: box.x + (index % columns) * (width + gap),
		y: box.y + Math.floor(index / columns) * (height + gap),
		width,
		height,
	}));
}

/** The part of `box` in which the cells have the pictures' own proportion, so none is cropped. */
function uncroppedPart(count: number, box: DesignBox, gap: number, aspect: number): DesignBox {
	const [cell, ...others] = cells(count, box, gap, aspect);
	const columns = 1 + others.filter(({ y }) => y === cell!.y).length;
	const rows = count / columns;
	const cellWidth = Math.min(cell!.width, cell!.height * aspect);
	const width = cellWidth * columns + gap * (columns - 1);
	const height = (cellWidth / aspect) * rows + gap * (rows - 1);
	return {
		x: box.x + (box.width - width) / 2,
		y: box.y + (box.height - height) / 2,
		width,
		height,
	};
}

/** The pictures in reading order, so that the first stays first. */
function inOrder(pictures: readonly DesignPicture[]): DesignPicture[] {
	return [...pictures].sort((a, b) => a.y - b.y || a.x - b.x);
}

export function picturePlans(facts: SlideFacts, color: PptxThemeColorRef): DesignPlan[] {
	const { title, body, fixed } = facts;
	const pictures = inOrder(facts.pictures);
	if (pictures.length === 0) return [];
	const { width, height, margin, gap, bottom } = pageOf(facts);
	// The middle proportion of all of them; one unlike the others shows whole or not in this grid.
	const aspects = pictures.map((picture) => pictureAspect(picture, facts)).sort((a, b) => a - b);
	const aspect = aspects[Math.floor(aspects.length / 2)]!;
	const hasText = title !== undefined || body !== undefined;

	const text = (area: DesignBox): DesignPlacement[] => {
		if (!body) return title ? [{ elementId: title.id, ...area, verticalAlign: 'middle' }] : [];
		const frame = plainFrame(facts, area);
		return [
			...(frame.title ? [{ ...frame.title, verticalAlign: 'bottom' as const }] : []),
			{ elementId: body.id, ...frame.content, verticalAlign: title ? 'top' : 'middle' },
		];
	};
	const images = (box: DesignBox, space: number, isCropped = true): DesignPlacement[] =>
		cells(
			pictures.length,
			isCropped ? box : uncroppedPart(pictures.length, box, space, aspect),
			space,
			aspect,
		).map((cell, index) => ({
			elementId: pictures[index]!.id,
			...cell,
			isCropped,
		}));
	/** A picture may run to the lower edge only where no footer, date or number is. */
	const lowest = (x: number, span: number): number =>
		fixed.some((element) => element.x < x + span && element.x + element.width > x)
			? bottom
			: height;
	const plans: DesignPlan[] = [];
	const inset = (area: DesignDecoration, by = gap): DesignBox => ({
		x: area.x + by,
		y: area.y + by,
		width: area.width - 2 * by,
		height: Math.min(area.y + area.height - by, bottom) - area.y - by,
	});

	if (pictures.length === 1) {
		const full: DesignPlacement = {
			elementId: pictures[0]!.id,
			x: 0,
			y: 0,
			width,
			height,
			isCropped: true,
			isBehind: true,
		};
		const wide = Math.round(width * 0.42);
		const areas: Array<[string, DesignDecoration]> = [
			[
				'bottom',
				{ shape: 'rect', x: 0, y: height * 0.66, width, height: height * 0.34, fill: color },
			],
			[
				'card',
				{
					shape: 'rect',
					x: margin,
					y: height * 0.2,
					width: wide,
					height: Math.min(bottom, height * 0.8) - height * 0.2,
					fill: { scheme: 'bg1' },
				},
			],
		];
		for (const [variant, area] of hasText ? areas : []) {
			plans.push({
				family: 'pictureFull',
				variant,
				place: [full, ...text(inset(area))],
				decorate: [area],
			});
		}
		if (!hasText) plans.push({ family: 'pictureFull', variant: 'only', place: [full] });
	}

	if (hasText) {
		// Half the slide, or more of it when a wide picture would lose too much.
		const share =
			[0.5, 0.58, 0.64].find((part) => {
				const [cell] = cells(
					pictures.length,
					{ x: 0, y: 0, width: width * part, height },
					gap / 4,
					aspect,
				);
				return cropLoss(aspect, cell!) < 0.33;
			}) ?? 0.5;
		const span = Math.round(width * share);
		const rest = width - span;
		for (const [variant, x] of [
			['right', rest],
			['left', 0],
		] as const) {
			const side = { x: x === 0 ? span : 0, y: 0, width: rest, height };
			const column = {
				x: side.x + margin,
				y: margin,
				width: rest - 2 * margin,
				height: bottom - margin,
			};
			const image = images({ x, y: 0, width: span, height: lowest(x, span) }, gap / 4);
			plans.push(
				{ family: 'pictureHalf', variant, place: [...text(column), ...image] },
				{
					family: 'pictureHalf',
					variant: `${variant}-colored`,
					place: [...text(column), ...image],
					decorate: [{ shape: 'rect', ...side, fill: color }],
				},
			);
		}
		const strip = Math.round(height * 0.5);
		plans.push({
			family: 'pictureStrip',
			variant: 'top',
			place: [
				...images({ x: 0, y: 0, width, height: strip }, gap / 4),
				...text({
					x: margin,
					y: strip + gap,
					width: width - 2 * margin,
					height: bottom - strip - gap,
				}),
			],
		});
	}

	// Framed pages: with text beside the pictures, or the pictures alone in the content area.
	for (const frame of pageFrames(facts, color)) {
		const { content } = frame;
		const share = content.width * 0.45;
		const beside = body
			? { ...content, x: content.x + share + gap, width: content.width - share - gap }
			: content;
		const place: DesignPlacement[] = [
			...(frame.title ? [frame.title] : []),
			...(body
				? [{ elementId: body.id, ...content, width: share, verticalAlign: 'middle' as const }]
				: []),
		];
		for (const isCropped of [true, false]) {
			plans.push({
				family: 'pictureGrid',
				variant: `${isCropped ? 'filled' : 'whole'}-${frame.family}-${frame.variant}`,
				place: [...place, ...images(beside, gap / 2, isCropped)],
				decorate: frame.decorate,
			});
		}
	}
	return plans;
}
