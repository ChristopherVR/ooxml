import type { TextStyle } from '../types/text';
import { elementParagraphGeometryEdits } from '../core/runtime/element-paragraph-geometry';

/** Resolve each spacing property on the paragraph before consulting its outline level. */
export function resolveParagraphSpacingProperties(
	own: TextStyle | undefined,
	body: TextStyle | undefined,
	level = 0,
): Pick<
	TextStyle,
	'paragraphSpacingBefore' | 'paragraphSpacingAfter' | 'lineSpacing' | 'lineSpacingExactPt'
> {
	const inherited = body?.inheritedParagraphSpacing?.[level];
	const edits = inherited ? elementParagraphGeometryEdits(body) : undefined;
	const before =
		own?.paragraphSpacingBefore ??
		(edits && 'paragraphSpacingBefore' in edits
			? edits.paragraphSpacingBefore
			: (inherited ?? body)?.paragraphSpacingBefore);
	const after =
		own?.paragraphSpacingAfter ??
		(edits && 'paragraphSpacingAfter' in edits
			? edits.paragraphSpacingAfter
			: (inherited ?? body)?.paragraphSpacingAfter);
	const line =
		own?.lineSpacing !== undefined || own?.lineSpacingExactPt !== undefined
			? own
			: edits && ('lineSpacing' in edits || 'lineSpacingExactPt' in edits)
				? body
				: (inherited ?? body);
	return {
		...(before !== undefined && { paragraphSpacingBefore: before }),
		...(after !== undefined && { paragraphSpacingAfter: after }),
		...(line?.lineSpacing !== undefined && { lineSpacing: line.lineSpacing }),
		...(line?.lineSpacingExactPt !== undefined && { lineSpacingExactPt: line.lineSpacingExactPt }),
	};
}
