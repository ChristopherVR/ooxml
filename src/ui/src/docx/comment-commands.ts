// Commands are shared core logic; this facade keeps the existing UI import path.
export {
	addComment,
	removeCommentAnchor,
	deleteComment,
	resolveComment,
	replyToComment,
	commentIdsAtSelection,
	commentAnchors,
	hasCommentAnchors,
	goToComment,
} from 'ooxml-core/docx/ui';
