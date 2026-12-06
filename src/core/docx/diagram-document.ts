// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Document-level SmartArt handling: completes every diagram found in the parsed blocks and reports
// what the model does and does not provide for them.
import type { DocxDiagram } from './diagram';
import type { Block } from './model';
import { forEachParagraph } from './parse-warnings';

/** Every diagram in the given blocks, in document order. */
export function diagramsIn(blocks: Block[]): DocxDiagram[] {
	const diagrams: DocxDiagram[] = [];
	forEachParagraph(blocks, (paragraph) => {
		for (const run of paragraph.runs) if (run.image?.diagram) diagrams.push(run.image.diagram);
	});
	return diagrams;
}

/** Model-level warnings about SmartArt: how diagrams are drawn, and what is approximate. */
export function diagramWarnings(blocks: Block[]): string[] {
	const diagrams = diagramsIn(blocks);
	const warnings: string[] = [];
	const saved = diagrams.filter((diagram) => diagram.rendering !== 'placeholder').length;
	const approximate = diagrams.filter((diagram) => !diagram.drawing && diagram.nodes.length).length;
	if (saved)
		warnings.push(
			`${saved} SmartArt diagram${saved === 1 ? ' is' : 's are'} drawn from the layout saved in the file; edits are laid out approximately, not as Word does.`,
		);
	if (approximate)
		warnings.push(
			`${approximate} SmartArt diagram${approximate === 1 ? ' without a saved layout is' : 's without a saved layout are'} laid out approximately.`,
		);
	const problems = diagrams.reduce((count, diagram) => count + diagram.issues.length, 0);
	if (problems > 0)
		warnings.push(
			`${problems} problem${problems === 1 ? '' : 's'} found reading SmartArt parts (see each diagram's issues).`,
		);
	return warnings;
}
