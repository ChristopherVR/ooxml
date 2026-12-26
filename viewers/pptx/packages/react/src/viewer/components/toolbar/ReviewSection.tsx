import {
	buildReviewRibbon,
	commentCounts,
	findCommentLocation,
	isReviewCommentCommand,
	reviewClearState,
	runReviewClearCommand,
	runReviewCommentCommand,
	runReviewProofing,
	trackActiveComment,
} from 'ooxml-ui/pptx';
import type { ReviewCommentsHost, RibbonControlId } from 'ooxml-ui/pptx';
import React, { useContext, useEffect, useRef, useState } from 'react';

import { useTranslation } from '../../i18n/use-translation';
import { CommentReadContext, useCommentRead } from '../comment-read-context';
import { useViewerCustomizationContext } from '../viewer-customization-context';
import { WebRibbonSection } from './WebRibbonSection';

export interface ReviewSectionProps {
	canEdit: boolean;
	spellCheckEnabled: boolean;
	onSetSpellCheckEnabled: (enabled: boolean) => void;
	onToggleComments?: (ensureOpen?: boolean) => void;
	isCommentsPanelOpen?: boolean;
	slideCommentCount?: number;
	/** Previous / Next / Delete on the deck's comments (absent: those stay disabled). */
	commentsHost?: ReviewCommentsHost;
	onCompare?: () => void;
	onOpenAccessibilityCheck?: () => void;
	onSetLanguage?: () => void;
}

export function ReviewSection(p: ReviewSectionProps): React.ReactElement {
	const { t } = useTranslation();
	const [activeCommentId, setActiveCommentId] = useState<string | null>(null);
	useEffect(() => trackActiveComment(document, setActiveCommentId), []);
	const customization = useViewerCustomizationContext();
	const { proofing } = customization;
	const read = useContext(CommentReadContext) ?? undefined;
	const readState = useCommentRead();
	const host = p.commentsHost;
	// A proofing dialog outlives the render that opened it and asks for the slides as they are.
	const hostRef = useRef(host);
	hostRef.current = host;
	const slides = host?.slides() ?? [];
	const counts = commentCounts(slides, host?.currentSlide() ?? 0);
	// A comment that was deleted elsewhere is no longer current.
	const hasActiveComment = findCommentLocation(slides, activeCommentId) !== null;
	const groups = buildReviewRibbon(t, {
		editable: p.canEdit,
		spellCheck: p.spellCheckEnabled,
		proofing,
		canAccessibility: Boolean(p.onOpenAccessibilityCheck),
		canLanguage: Boolean(p.onSetLanguage),
		canCompare: Boolean(p.onCompare),
		canComments: Boolean(p.onToggleComments),
		commentsOpen: p.isCommentsPanelOpen,
		commentCount: p.slideCommentCount,
		totalCommentCount: counts.total,
		canNavigateComments: Boolean(host),
		hasActiveComment,
		...reviewClearState({ read: readState, host }, customization),
	});
	const request = (id: RibbonControlId, origin: Element) => {
		const proofed = runReviewProofing(id, {
			providers: proofing,
			host: () => hostRef.current,
			editable: p.canEdit,
			translate: t,
			origin,
		});
		if (proofed) {
			return;
		}
		if (runReviewClearCommand(id, { read, host, editable: p.canEdit })) {
			return;
		}
		if (isReviewCommentCommand(id)) {
			const navigation = id === 'review.comments.previous' || id === 'review.comments.next';
			if (host && (navigation || p.canEdit)) {
				const next = runReviewCommentCommand(id, host, activeCommentId);
				if (next !== undefined) {
					setActiveCommentId(next);
				}
			}
			return;
		}
		switch (id) {
			case 'review.proofing.spelling':
				p.onSetSpellCheckEnabled(!p.spellCheckEnabled);
				break;
			case 'review.accessibility.check':
				p.onOpenAccessibilityCheck?.();
				break;
			case 'review.language.language':
				p.onSetLanguage?.();
				break;
			case 'review.compare.compare':
				if (p.canEdit) {
					p.onCompare?.();
				}
				break;
			case 'review.comments.newComment':
				p.onToggleComments?.(true);
				break;
			case 'review.comments.showComments':
				p.onToggleComments?.();
				break;
		}
	};
	return <WebRibbonSection groups={groups} onCommand={request} />;
}
