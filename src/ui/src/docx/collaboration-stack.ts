// Everything `<docx-editor>` needs once a document is shared: the step client of
// `startCollaboration` with its presence, the check of a co-author's markup, the Yjs binding of `startYjsCollaboration` with its
// cursors, and the room sessions of the `collaboration` property. It brings in Yjs,
// y-prosemirror, prosemirror-collab and `ooxml-core/collab`, so the editor reaches it only through
// `collaboration-loader.ts`: `ooxml-ui/docx` provides it up front, `ooxml-ui/docx/editor` loads
// it on the first share (`prepareDocxCollaboration`).
import { openCollaborationSession } from 'ooxml-core/collab';
import {
	CollaborationClient,
	equationEdited,
	ownMarkup,
	provideStoryMerge,
	refreshWordYjsPresence,
	withOwnMarkup,
	wordRoomContents,
	wordRoomStarted,
	WordYjsCollaboration,
} from 'ooxml-core/docx/ui';
import {
	withFileLists,
	withKnownLists,
	withRoomNumbers,
	withSavedNumbers,
	WordYjsLists,
} from 'ooxml-core/docx/shared-lists';
import { mergeStories, RoomStories, SharedTables } from 'ooxml-core/docx/shared-content';
import { EditorPresence } from './editor-presence';
import { clearLeftOut, reportLeftOut } from './left-out-notice';
import { reportReplacedChanges } from './replaced-changes';
import * as sharedBody from './shared-body';
import * as sharedSettings from './shared-settings';
import { installRoomLists, sharedListsPlugin } from './shared-list-definitions';
import { SharedDrawings } from './shared-save';
import { yjsPresence } from './yjs-presence';

export const docxCollaborationStack = {
	CollaborationClient,
	EditorPresence,
	clearLeftOut,
	WordYjsCollaboration,
	WordYjsLists,
	equationEdited,
	installRoomLists,
	mergeStories,
	openCollaborationSession,
	ownMarkup,
	provideStoryMerge,
	refreshWordYjsPresence,
	reportLeftOut,
	reportReplacedChanges,
	sharedBody,
	sharedSettings,
	sharedListsPlugin,
	RoomStories,
	SharedDrawings,
	SharedTables,
	withFileLists,
	withKnownLists,
	withOwnMarkup,
	withRoomNumbers,
	withSavedNumbers,
	wordRoomContents,
	wordRoomStarted,
	yjsPresence,
};

export type DocxCollaborationStack = typeof docxCollaborationStack;
