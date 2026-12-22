import type { PptxElement } from 'pptx-viewer-core';
import { createContext } from 'react';

/** The elements the Format pane formats, primary first; empty outside it. */
export const FormatSelectionContext = /* @__PURE__ */ createContext<readonly PptxElement[]>([]);
