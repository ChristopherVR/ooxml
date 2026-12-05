/**
 * Escapes text for SVG markup the layout builds, in element text and in double- or single-quoted
 * attributes. Unlike the writer's `escapeAttr` it never returns its input unchanged, so a caller
 * can see at a glance that every interpolated value went through it.
 */
export const escapeSvg = (text: string): string =>
	text
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&#39;');
