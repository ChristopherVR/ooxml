// LaTeX straight to Office Math markup, apart from the writer (`omml-to-xml.ts`): what only writes
// a tree it built, such as Word's old EQ fields, does not need the LaTeX reader.
import { convertLatexToOmml } from './latex-to-omml';
import type { OmmlNode } from './omml-node';
import { ommlToXml } from './omml-to-xml';

/**
 * Office Math markup for LaTeX: an `m:oMathPara` for a display equation, an `m:oMath` for an inline
 * one. Returns undefined for empty input and throws the converter's error for LaTeX it cannot read.
 */
export function latexToOmmlXml(latex: string, display: boolean): string | undefined {
	const tree = convertLatexToOmml(latex);
	const para = tree['m:oMathPara'] as OmmlNode | undefined;
	const math = para?.['m:oMath'];
	if (!math) return undefined;
	return ommlToXml(display ? tree : { 'm:oMath': math });
}
