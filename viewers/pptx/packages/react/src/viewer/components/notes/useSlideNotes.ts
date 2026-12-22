import {
	NotesFieldSession,
	defaultRichEnabled,
	handleNotesFieldKey,
	insertHyperlinkAtSelection,
} from 'ooxml-ui/pptx';
import type { NotesEdit, NotesParagraphCommand } from 'ooxml-ui/pptx';
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'pptx-viewer-core';
import type React from 'react';
import { useCallback, useEffect, useRef, useState } from 'react';

import { safeOpenUrl } from '../../utils/hyperlink-security';
import { DEBOUNCE_MS } from './notes-utils';

interface UseSlideNotesOptions {
	activeSlide: PptxSlide | undefined;
	/** The presentation load the slide comes from: notes still typed are not carried into another. */
	deckLoad?: number;
	isExpanded: boolean;
	canEdit: boolean;
	onToggle: () => void;
	onUpdateNotes: (text: string, segments?: TextSegment[], slideId?: string) => void;
	/**
	 * The deck's notes master `<p:notesStyle>` (`PptxData.notesMaster.
	 * notesStyle`), when loaded. The editor shows a run with no size or colour
	 * of its own in the deck's notes-text default; it is never saved.
	 */
	notesStyle?: PptxTextStyleLevels;
}

export function useSlideNotes({
	activeSlide,
	deckLoad,
	isExpanded,
	canEdit,
	onToggle,
	onUpdateNotes,
	notesStyle,
}: UseSlideNotesOptions) {
	// The notes as typed, ahead of React's render: when to take over the slide's notes and what
	// to commit. A blur or key commit can run before the render that follows an edit.
	const [session] = useState(() => {
		const created = new NotesFieldSession();
		created.leave(undefined, deckLoad);
		created.sync(activeSlide);
		return created;
	});
	const [draft, setDraft] = useState(session.text);
	const [draftSegments, setDraftSegments] = useState<TextSegment[]>(session.segments);
	const [isRichEditEnabled, setIsRichEditEnabled] = useState<boolean>(defaultRichEnabled);
	const [showPrintDialog, setShowPrintDialog] = useState(false);

	const debounceRef = useRef<ReturnType<typeof setTimeout> | null>(null);
	const textareaRef = useRef<HTMLTextAreaElement>(null);
	const richEditorRef = useRef<HTMLDivElement>(null);
	// True when the pending draftSegments change came from the user typing inside
	// the rich editor (handleRichInput). In that case the contentEditable DOM
	// already reflects the new content, so the seeding effect must NOT rewrite
	// innerHTML; doing so collapses the caret to offset 0 and every subsequent
	// keystroke lands at the start, producing reversed text. See handleRichInput.
	const isInternalInputRef = useRef(false);
	/** The newest callback: it knows the slides as they are when a pending edit is written. */
	const latestUpdateRef = useRef(onUpdateNotes);
	latestUpdateRef.current = onUpdateNotes;
	const showDraft = useCallback(() => {
		setDraft(session.text);
		setDraftSegments(session.segments);
	}, [session]);

	const commit = useCallback((edit: NotesEdit | undefined) => {
		if (debounceRef.current) {
			clearTimeout(debounceRef.current);
			debounceRef.current = null;
		}
		if (edit) {
			latestUpdateRef.current(edit.text, edit.segments, edit.slideId);
		}
	}, []);
	const flush = useCallback(() => commit(session.take()), [commit, session]);

	const scheduleSave = useCallback(() => {
		if (debounceRef.current) {
			clearTimeout(debounceRef.current);
		}
		debounceRef.current = setTimeout(flush, DEBOUNCE_MS);
	}, [flush]);

	useEffect(() => {
		// Another slide: what was typed belongs to the one before.
		const left = session.leave(activeSlide, deckLoad);
		if (left) {
			commit(left);
		}
		if (session.sync(activeSlide)) {
			showDraft();
		}
	}, [activeSlide, commit, deckLoad, session, showDraft]);

	useEffect(() => {
		if (!isRichEditEnabled || !isExpanded || !canEdit || !richEditorRef.current) {
			return;
		}
		// Skip re-seeding when the change originated from the user's own typing;
		// the DOM is already correct and rewriting innerHTML would reset the caret.
		if (isInternalInputRef.current) {
			isInternalInputRef.current = false;
			return;
		}
		session.fill(richEditorRef.current, notesStyle);
	}, [canEdit, draftSegments, isExpanded, isRichEditEnabled, notesStyle, session]);

	useEffect(() => {
		return () => {
			if (debounceRef.current) {
				clearTimeout(debounceRef.current);
			}
		};
	}, []);

	const handlePlainChange = useCallback(
		(e: React.ChangeEvent<HTMLTextAreaElement>) => {
			session.edit(e.target.value);
			showDraft();
			// As typed: the notes drop a line break at the end, and the box would swallow the Enter.
			setDraft(e.target.value);
			scheduleSave();
		},
		[scheduleSave, session, showDraft],
	);

	const handleKeyDownPlain = useCallback(
		(e: React.KeyboardEvent<HTMLTextAreaElement>) => {
			handleNotesFieldKey(e.nativeEvent, () => {
				flush();
				onToggle();
			});
		},
		[flush, onToggle],
	);

	const handleRichInput = useCallback(() => {
		if (!richEditorRef.current) {
			return;
		}
		if (!session.read(richEditorRef.current)) {
			return;
		}
		// Mark this draftSegments update as originating from in-editor typing so the
		// seeding effect leaves the live DOM (and the caret) untouched.
		isInternalInputRef.current = true;
		showDraft();
		scheduleSave();
	}, [scheduleSave, session, showDraft]);

	const runParagraphCommand = useCallback(
		(command: NotesParagraphCommand) => {
			if (!richEditorRef.current) {
				return;
			}
			session.command(richEditorRef.current, command, notesStyle);
			showDraft();
			scheduleSave();
			richEditorRef.current.focus();
		},
		[notesStyle, scheduleSave, session, showDraft],
	);

	const applyRichCommand = useCallback(
		(command: 'bold' | 'italic' | 'underline' | 'strikeThrough') => {
			// Focus first: a keyboard-activated toolbar button leaves focus outside the editor.
			richEditorRef.current?.focus();
			document.execCommand(command);
			handleRichInput();
		},
		[handleRichInput],
	);

	const toggleBulletList = useCallback(() => runParagraphCommand('bullet'), [runParagraphCommand]);
	const toggleNumberedList = useCallback(
		() => runParagraphCommand('numbered'),
		[runParagraphCommand],
	);
	const handleIndent = useCallback(() => runParagraphCommand('indent'), [runParagraphCommand]);
	const handleOutdent = useCallback(() => runParagraphCommand('outdent'), [runParagraphCommand]);

	const handleKeyDownRich = useCallback(
		(e: React.KeyboardEvent<HTMLDivElement>) => {
			handleNotesFieldKey(e.nativeEvent, () => {
				flush();
				onToggle();
			});
		},
		[flush, onToggle],
	);

	const handleInsertLink = useCallback(
		(url: string, displayText: string) => {
			if (!richEditorRef.current) {
				return;
			}
			richEditorRef.current.focus();
			insertHyperlinkAtSelection(url, displayText);
			handleRichInput();
		},
		[handleRichInput],
	);

	const handleEditorClick = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
		const target = e.target;
		if (!(target instanceof HTMLAnchorElement)) {
			return;
		}
		const href = target.getAttribute('data-hyperlink') || target.getAttribute('href');
		if (href && (e.ctrlKey || e.metaKey)) {
			e.preventDefault();
			// Route through safeOpenUrl so javascript:/data: schemes can't execute
			// when the user Ctrl+clicks an anchor in untrusted PPTX notes content.
			safeOpenUrl(href);
		}
	}, []);

	return {
		draft,
		draftSegments,
		isRichEditEnabled,
		setIsRichEditEnabled,
		showPrintDialog,
		setShowPrintDialog,
		textareaRef,
		richEditorRef,
		handlePlainChange,
		handleRichInput,
		handleBlur: flush,
		handleKeyDownPlain,
		handleKeyDownRich,
		applyRichCommand,
		toggleBulletList,
		toggleNumberedList,
		handleIndent,
		handleOutdent,
		handleInsertLink,
		handleEditorClick,
	} as const;
}
