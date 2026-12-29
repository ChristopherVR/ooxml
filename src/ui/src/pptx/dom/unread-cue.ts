import { describedBy, UNREAD_LABEL_CLASS } from '../index';
import type { UnreadCue } from '../index';

import { createEl } from './dom';

/**
 * Show (or take away) the unread cue of a comment's marker or a slide's thumbnail in place, so the
 * element keeps the focus: the marking attribute, and the text it points at beside any other
 * description it has.
 */
export function showUnreadCue(
	doc: Document,
	el: HTMLElement,
	attribute: string,
	cue: Omit<UnreadCue, 'marker'> & { readonly marker: string | undefined },
	label: string,
): void {
	const old = [...el.children].find((child) => child.classList.contains(UNREAD_LABEL_CLASS));
	const others = (el.getAttribute('aria-describedby') ?? '')
		.split(' ')
		.filter((id) => id && id !== old?.id);
	old?.remove();
	el.toggleAttribute(attribute, cue.unread);
	if (cue.labelId) {
		el.setAttribute(attribute, cue.marker ?? 'true');
		const text = createEl(doc, 'span', UNREAD_LABEL_CLASS);
		text.id = cue.labelId;
		text.textContent = label;
		el.append(text);
	}
	const description = describedBy(...others, cue.labelId);
	if (description) {
		el.setAttribute('aria-describedby', description);
	} else {
		el.removeAttribute('aria-describedby');
	}
}
