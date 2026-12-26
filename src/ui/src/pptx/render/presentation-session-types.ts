export interface PresentationSnapshot {
	slideIndex: number;
	buildStep: number;
	sequence: number;
	blackout: 'none' | 'black' | 'white';
	paused: boolean;
	elapsedMs: number;
	zoom?: PresentationZoomState;
	pointer?: PresentationPointerState;
	inkStrokes?: PresentationInkStroke[];
	/**
	 * Whether ink markup is drawn (PowerPoint's Ctrl+M). Undefined means visible,
	 * so existing snapshots keep showing their ink. Hiding never discards the
	 * strokes, which stay in `inkStrokes` and can be kept on exit.
	 */
	inkMarkupVisible?: boolean;
	caption?: string;
	subtitlesVisible?: boolean;
	/**
	 * Which deck `slideIndex` counts in, once the deck changed under a running show; 0 or undefined
	 * is the one the audience was opened with. Set on the way to the audience only.
	 */
	deckRevision?: number;
}

export interface PresentationZoomState {
	scale: number;
	originX: number;
	originY: number;
}

export type PresentationPointerTool = 'none' | 'laser' | 'pen' | 'highlighter' | 'eraser';

export interface PresentationPointerState {
	tool: PresentationPointerTool;
	x: number;
	y: number;
	color: string;
}

export interface PresentationInkPoint {
	x: number;
	y: number;
}

export interface PresentationInkStroke {
	id: string;
	slideIndex: number;
	tool: 'pen' | 'highlighter';
	color: string;
	width: number;
	points: PresentationInkPoint[];
}

export interface PresentationAudienceReadyMessage {
	origin: 'pptx-viewer-presenter';
	type: 'audience-ready';
	sessionId: string;
}

export interface PresentationStateMessage {
	origin: 'pptx-viewer-presenter';
	type: 'presenter-state';
	sessionId: string;
	snapshot: PresentationSnapshot;
}

export interface PresentationSlideChangeMessage {
	origin: 'pptx-viewer-presenter';
	type: 'presenter-slide-change';
	sessionId: string;
	slideIndex: number;
}

export interface PresentationExitMessage {
	origin: 'pptx-viewer-presenter';
	type: 'presenter-exit';
	sessionId: string;
}

/** The presenter stored a changed deck for the audience, under the same session. */
export interface PresentationDeckMessage {
	origin: 'pptx-viewer-presenter';
	type: 'presenter-deck';
	sessionId: string;
	revision: number;
}

/** The audience has that deck ready to show. */
export interface PresentationDeckReadyMessage {
	origin: 'pptx-viewer-presenter';
	type: 'audience-deck-ready';
	sessionId: string;
	revision: number;
}

export type PresentationSessionMessage =
	| PresentationDeckMessage
	| PresentationDeckReadyMessage
	| PresentationAudienceReadyMessage
	| PresentationStateMessage
	| PresentationSlideChangeMessage
	| PresentationExitMessage;
