import { documentParagraphs } from './cell-blocks';
import type { Block } from './model';
import type { ShapeSpec } from './shape-model';

/** Package media used by story drawings, including pictures inside shapes and groups. */
export function picturePartNames(blocks: readonly Block[]): Set<string> {
	const parts = new Set<string>();
	const stories = [blocks];
	const groups: ShapeSpec[] = [];
	for (const story of stories) {
		for (const paragraph of documentParagraphs(story)) {
			for (const { image } of paragraph.runs) {
				if (!image) continue;
				for (const part of [
					image.partName,
					image.svgPartName,
					image.pictureFill?.layer?.partName,
					...Object.values(image.diagram?.drawing?.pictureParts ?? {}),
					...Object.values(image.diagram?.layoutSource?.pictureParts ?? {}),
				])
					if (part) parts.add(part);
				if (image.textBoxContent) stories.push(image.textBoxContent.blocks);
				if (image.shape?.groupChildren) groups.push(image.shape);
			}
		}
		for (const group of groups)
			for (const child of group.groupChildren ?? []) {
				if (child.textBoxContent) stories.push(child.textBoxContent.blocks);
				if (child.picture?.partName) parts.add(child.picture.partName);
				if (child.shape?.groupChildren) groups.push(child.shape);
			}
		groups.length = 0;
	}
	return parts;
}
