import type { AccessibilityCheckOptions, AccessibilityReport } from './accessibility-check';
import type { DocumentModel } from './model';

/**
 * What Word's Accessibility Checker is documented to report about a document: errors,
 * warnings and tips, each with its place. The rules load only when a check is asked for, and with
 * them the layout entry, by name: a host that shows the document has it already.
 */
export async function checkDocumentAccessibility(
	model: DocumentModel,
	options: AccessibilityCheckOptions = {},
): Promise<AccessibilityReport> {
	const [{ checkAccessibility }, layout] = await Promise.all([
		import('./accessibility-check'),
		import('ooxml-core/docx/layout'),
	]);
	return checkAccessibility(model, layout, options);
}
