import type { Block, Paragraph } from '../model';
import type { ShapeSpec } from '../shape-model';

function lines(blocks: Block[]): string[] {
	return blocks.flatMap((block) =>
		block.type === 'paragraph' ? [block.runs.map((run) => run.text).join('')] : [],
	);
}

type Story = (blocks: Block[]) => Block[];

function mapMembers(shape: ShapeSpec, map: Story): ShapeSpec {
	if (!shape.groupChildren) return shape;
	let changed = false;
	const groupChildren = shape.groupChildren.map((member) => {
		if (!member.shape) return member;
		const next = mapMembers(member.shape, map);
		const content = member.textBoxContent;
		const blocks = content?.blocks.length ? map(content.blocks) : undefined;
		if (content && blocks && blocks !== content.blocks) {
			changed = true;
			return {
				...member,
				shape: { ...next, ...(next.text && { text: lines(blocks) }) },
				textBoxContent: { ...content, blocks },
			};
		}
		if (next === member.shape) return member;
		changed = true;
		return { ...member, shape: next };
	});
	return changed ? { ...shape, groupChildren } : shape;
}

/** The inventory, region expander and field evaluator visit the same stories. */
export function mapMergeTextBoxes(paragraph: Paragraph, map: Story): Paragraph {
	let changed = false;
	const runs = paragraph.runs.map((run) => {
		const image = run.image;
		if (!image) return run;
		const shape = image.shape && mapMembers(image.shape, map);
		const content = image.textBoxContent;
		const blocks =
			content?.blocks.length && !image.textBoxEditable ? map(content.blocks) : undefined;
		if (content && blocks && blocks !== content.blocks) {
			changed = true;
			return {
				...run,
				image: {
					...image,
					...(shape && { shape }),
					textBoxContent: { ...content, blocks },
					...(image.textBoxText && { textBoxText: lines(blocks) }),
				},
			};
		}
		if (!shape || shape === image.shape) return run;
		changed = true;
		return { ...run, image: { ...image, shape } };
	});
	return changed ? { ...paragraph, runs } : paragraph;
}
