import { checkVisioAlternativeText } from 'ooxml-core/visio';
import { followAccessibility, type AccessibilityFollower } from '../chrome/accessibility-host';
import type { AccessibilityStatus } from '../chrome/accessibility-watch';
import type { ViewerController } from './controller';
import { sharedOptionText, type VisioLocale } from './ribbon-locale';

const WORDS: Record<AccessibilityStatus, string> = {
	good: 'Accessibility: Good to go',
	investigate: 'Accessibility: Investigate',
};

/** File > Options > Accessibility at work in Visio; its ribbon keeps the ScreenTip setting itself. */
export function followDrawingAccessibility(
	root: ShadowRoot,
	controller: ViewerController,
	locale: () => VisioLocale,
	open: () => void,
): AccessibilityFollower {
	const item = root.querySelector<HTMLElement>('[data-accessibility-status]')!;
	item.addEventListener('office-status-activate', open);
	const follower = followAccessibility({
		element: root.host as HTMLElement,
		chrome: [],
		check: {
			revision: () => controller.state.document ?? undefined,
			check: () => {
				const { document } = controller.state;
				return document ? checkVisioAlternativeText(document).length : 0;
			},
			show(status) {
				item.hidden = !status;
				item.setAttribute('value', status ? sharedOptionText(locale(), WORDS[status]) : '');
				item.title = status ? sharedOptionText(locale(), 'Show the accessibility results') : '';
			},
		},
	});
	return {
		touch: follower.touch,
		detach() {
			item.removeEventListener('office-status-activate', open);
			follower.detach();
		},
	};
}
