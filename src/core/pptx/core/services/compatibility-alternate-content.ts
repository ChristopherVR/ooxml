import type { PptxCompatibilityWarning, XmlObject } from '../types';
import { isAlternateContentChoiceSupported } from '../utils/alternate-content';

interface AlternateContentWarning {
	code: string;
	message: string;
	severity: PptxCompatibilityWarning['severity'];
	scope: 'presentation' | 'slide';
	slideId?: string | undefined;
	xmlPath: string;
}

export function inspectAlternateContentWarnings(
	node: unknown,
	scope: 'presentation' | 'slide',
	slideId: string | undefined,
	path: string,
	report: (warning: AlternateContentWarning) => void,
): void {
	// The path of a visited node is only needed when a warning is reported, which
	// is rare. Building a template string per key of the whole tree cost more than
	// the walk itself, so the walk keeps the path as segments and joins them on
	// demand.
	walk(node, scope, slideId, path, [], report);
}

function walk(
	node: unknown,
	scope: 'presentation' | 'slide',
	slideId: string | undefined,
	basePath: string,
	segments: string[],
	report: (warning: AlternateContentWarning) => void,
): void {
	if (!node || typeof node !== 'object') {
		return;
	}
	if (Array.isArray(node)) {
		for (let index = 0; index < node.length; index++) {
			const item: unknown = node[index];
			if (!item || typeof item !== 'object') {
				continue;
			}
			segments.push(`[${index}]`);
			walk(item, scope, slideId, basePath, segments, report);
			segments.pop();
		}
		return;
	}
	for (const key of Object.keys(node)) {
		const value: unknown = (node as XmlObject)[key];
		if (key === 'mc:AlternateContent') {
			for (const block of asArray(value)) {
				for (const choice of asArray(block?.['mc:Choice'])) {
					if (isAlternateContentChoiceSupported(choice)) {
						continue;
					}
					if (isLegacyChoiceWithFallback(choice, block)) {
						continue;
					}
					const requires = String(choice['@_Requires'] || '(missing)');
					report({
						code: 'UNSUPPORTED_ALTERNATE_CONTENT_CHOICE',
						message: `An mc:Choice requiring "${requires}" is not implemented; its fallback is used when available.`,
						severity: block?.['mc:Fallback'] ? 'info' : 'warning',
						scope,
						slideId,
						xmlPath: `${basePath}${segments.join('')}/mc:AlternateContent/mc:Choice`,
					});
				}
			}
		}
		if (value && typeof value === 'object') {
			segments.push(`/${key}`);
			walk(value, scope, slideId, basePath, segments, report);
			segments.pop();
		}
	}
}

/**
 * `Requires` tokens that name an OLDER format than the `mc:Fallback`
 * beside them, so taking the Fallback loses nothing.
 *
 * PowerPoint writes every OLE object and ActiveX control as an `mc:Choice
 * Requires="v"` (VML, the pre-2007 drawing format) next to an `mc:Fallback`
 * holding the same `p:oleObj` / `p:control` plus its DrawingML preview
 * `p:pic`. The reader takes the Fallback, which is the modern form, so
 * reporting the Choice told the user a "newer PowerPoint feature" had been
 * replaced when nothing was. A Choice with no Fallback, or one that also
 * requires any other unsupported token, still reports.
 */
const LEGACY_CHOICE_NAMESPACES: ReadonlySet<string> = new Set(['v']);

function isLegacyChoiceWithFallback(choice: XmlObject, block: XmlObject | undefined): boolean {
	if (!block?.['mc:Fallback']) {
		return false;
	}
	const tokens = String(choice['@_Requires'] ?? '')
		.trim()
		.split(/\s+/)
		.filter(Boolean);
	return tokens.length > 0 && tokens.every((token) => LEGACY_CHOICE_NAMESPACES.has(token));
}

function asArray(value: unknown): XmlObject[] {
	if (!value) {
		return [];
	}
	return (Array.isArray(value) ? value : [value]) as XmlObject[];
}
