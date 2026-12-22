import type { PptxData, PptxHandler, PptxSlide } from 'pptx-viewer-core';

export const LONG_DECK: number;
export function longPresentation(Handler: typeof PptxHandler): Promise<Uint8Array>;
export function holdPresentationParse(
	Handler: typeof PptxHandler,
	count?: number,
	amend?: (data: PptxData) => PptxData,
): { entered: Promise<void>; release(): void; fail(): void };
export function slideTitles(slides: readonly PptxSlide[]): (string | null)[];
