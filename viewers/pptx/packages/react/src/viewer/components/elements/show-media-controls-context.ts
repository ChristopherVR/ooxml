import { createContext } from 'react';

/**
 * The deck's Slide Show > Show Media Controls (`p14:showMediaCtrls`): whether a
 * running show offers the hover control bar on its video and audio.
 * `PowerPointViewer` provides it; outside a viewer it is on, PowerPoint's default.
 */
export const ShowMediaControlsContext = /* @__PURE__ */ createContext(true);

/**
 * The deck's Slide Show > Play Narrations (`p:showPr/@showNarration`): whether a running show lets
 * the narration of its slides be heard. On outside a viewer, PowerPoint's default.
 */
export const PlayNarrationsContext = /* @__PURE__ */ createContext(true);
