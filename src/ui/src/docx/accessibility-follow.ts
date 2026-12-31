import { checkDocumentAccessibility } from 'ooxml-core/docx';
import { followAccessibility, type AccessibilityFollower } from '../chrome/accessibility-host';
import { currentModel } from './current-model';
import type { EditorCore } from './editor-core';

/** File > Options > Accessibility at work in Word. A custom surface has no status bar to report in. */
export function followDocumentAccessibility(core: EditorCore): AccessibilityFollower {
	const { shell } = core;
	const { chrome } = shell;
	const follower = followAccessibility({
		element: core.element,
		chrome: [
			chrome?.titleBar.element,
			chrome?.titleBar.quickAccessRow,
			shell.toolbar,
			chrome?.statusBar.element,
		].filter((part) => part !== undefined),
		problemEvent: 'document-error',
		...(chrome && {
			check: {
				revision: () => `${core.fileGeneration}:${core.revision}`,
				async check() {
					const { issues } = await checkDocumentAccessibility(currentModel(core));
					return issues.filter(({ severity }) => severity !== 'tip').length;
				},
				show: (status) => chrome.statusBar.setAccessibility(status),
			},
		}),
	});
	shell.accessibility = follower;
	return follower;
}
