import type { AccessibilityCheckOptions, AccessibilityReport } from './accessibility-check';
import type { DocumentModel } from './model';

/**
 * What Word's Accessibility Checker is documented to report about a document's body: errors,
 * warnings and tips, each with its place. The rules load only when a check is asked for.
 */
export async function checkDocumentAccessibility(
	model: DocumentModel,
	options: AccessibilityCheckOptions = {},
): Promise<AccessibilityReport> {
	const { checkAccessibility } = await import('./accessibility-check');
	return checkAccessibility(model, options);
}
