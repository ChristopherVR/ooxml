/**
 * The link editor's fields as the shared hyperlink dialog hooks see them (one
 * address, one ScreenTip), and an answer from a hook back into the fields.
 */
import type { HyperlinkEditData, ViewerHyperlinkDraft } from 'ooxml-ui/pptx';

import { parseEmailUrl, resolveHyperlinkEditResult } from './hyperlink-edit-utils';

export function hyperlinkDraftOf(data: HyperlinkEditData): ViewerHyperlinkDraft {
	const { targetType: kind, tooltip } = data;
	const url = kind === 'slide' || kind === 'action' ? '' : resolveHyperlinkEditResult(data).url;
	return { kind, url, tooltip };
}

export function withHyperlinkDraft(
	data: HyperlinkEditData,
	{ url, tooltip }: ViewerHyperlinkDraft,
): HyperlinkEditData {
	switch (data.targetType) {
		case 'url':
			return { ...data, tooltip, url };
		case 'file':
			return { ...data, tooltip, filePath: url };
		case 'email': {
			const { address, subject } = parseEmailUrl(url);
			return { ...data, tooltip, emailAddress: address, emailSubject: subject };
		}
		default:
			return { ...data, tooltip };
	}
}
