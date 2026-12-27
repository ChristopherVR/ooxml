// A worksheet drawing painted from its SVG, and the pictures and charts inside a group. The group's
// SVG holds an empty slot for each of them, so a member keeps its place in the group's order and
// follows the group's placement, scale and transforms, and is painted like one on the sheet itself.
import {
	collectSvgImages,
	drawSvgLayers,
	loadSvgLetters,
	parseSvgMarkup,
	pdfDataPictureResource,
	type PdfFontSet,
	type PdfImageResource,
	type PdfVectorPage,
	type SvgFontFamilyMapper,
} from '../../pdf/write';
import type { PixelBox } from '../layout/anchors';
import type { ChartObject, ImageObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import type { WorksheetDrawing } from './paint-drawing';
import { turnsCamera } from './picture-look';

type Paint = WorksheetDrawing['paint'];
type Omit = (kind: string, reason: string) => void;

/** A picture or chart of a group, and where it goes in the pixels of the group's own drawing. */
interface PaintedMember {
	paint: Paint;
	box: PixelBox;
}

interface SvgPaintOptions {
	kind: string;
	fonts: PdfFontSet;
	omit: Omit;
	familyOf?: SvgFontFamilyMapper | undefined;
	notes?: readonly string[];
	members?: ReadonlyMap<string, PaintedMember> | undefined;
	/** Painted over the graphic, in its coordinates. */
	over?: ((page: PdfVectorPage, warn: (reason: string) => void) => void) | undefined;
}

/** Paints `markup` with its corner at the given point; undefined when it is not an SVG. */
export async function svgPainter(
	markup: string,
	{ kind, fonts, omit, familyOf, notes = [], members, over }: SvgPaintOptions,
): Promise<Paint | undefined> {
	const svg = await parseSvgMarkup(markup);
	if (!svg) return undefined;
	const images = new Map<string, PdfImageResource>();
	for (const href of collectSvgImages(svg)) {
		const image = pdfDataPictureResource(href);
		if (image) images.set(href, image);
	}
	const letters = await loadSvgLetters(svg);
	return (page, x, y, warn) => {
		page.save();
		page.concat([1, 0, 0, 1, x, y]);
		const result = drawSvgLayers(
			page,
			svg,
			images,
			fonts,
			1,
			familyOf,
			(slot, target) => {
				const member = members?.get(slot);
				member?.paint(target, member.box.x, member.box.y, warn);
			},
			letters,
		);
		over?.(page, warn);
		page.restore();
		for (const reason of result.omitted) omit(kind, reason);
		for (const note of notes) warn(note);
		for (const note of result.notes) warn(note);
	};
}

const turns = (node: ShapeNode): boolean =>
	!!((node.rotation ?? 0) % 360) ||
	!!node.flipH ||
	!!node.flipV ||
	(node.kind === 'group' && turnsCamera(node.scene3d));

export class GroupMembers {
	readonly #slots: { node: ShapeNode; box: PixelBox }[] = [];
	/** The charts that a turn or flip, their own or of a group around them, reaches. */
	readonly #turned = new Set<ShapeNode>();

	constructor(group: ShapeNode) {
		this.#mark(group, false);
	}

	#mark(node: ShapeNode, turned: boolean): void {
		const now = turned || turns(node);
		if (now && node.member?.kind === 'chart') this.#turned.add(node);
		for (const child of node.children ?? []) this.#mark(child, now);
	}

	/** The `member` painter of `shapeSvg`: an empty slot, noted with its place. */
	readonly slot = (node: ShapeNode, box: PixelBox): string | undefined => {
		if (!(box.w > 0 && box.h > 0) || !Number.isFinite(box.x + box.y + box.w + box.h))
			return undefined;
		return `<g data-pdf-slot="${this.#slots.push({ node, box }) - 1}"/>`;
	};

	/** What goes in the slots; a member that cannot be drawn is reported and leaves its slot empty. */
	async prepare(
		draw: {
			picture(image: ImageObject, box: PixelBox): Promise<Paint | undefined>;
			chart(chart: ChartObject, box: PixelBox): Promise<Paint | undefined>;
		},
		omit: Omit,
	): Promise<ReadonlyMap<string, PaintedMember>> {
		const painted = new Map<string, PaintedMember>();
		for (const [index, { node, box }] of this.#slots.entries()) {
			const { member } = node;
			let paint: Paint | undefined;
			if (member?.kind === 'image') {
				// The slot is inside the member's own turn and flip.
				const upright = { ...member };
				delete upright.rotation;
				delete upright.flipH;
				delete upright.flipV;
				paint = await draw.picture(upright, box);
				if (!paint) omit('picture', 'A worksheet picture could not be decoded.');
			} else if (member && this.#turned.has(node))
				omit('group', 'A chart inside a turned or flipped group is not drawn in PDF export.');
			else if (member) {
				paint = await draw.chart(member, box);
				if (!paint) omit('chart', 'The worksheet drawing could not be rendered.');
			}
			if (paint) painted.set(String(index), { paint, box });
		}
		return painted;
	}
}
