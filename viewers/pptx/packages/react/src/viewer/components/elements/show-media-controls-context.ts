import { createContext } from 'react';

/**
 * The deck's Slide Show > Show Media Controls (`p14:showMediaCtrls`): whether a
 * running show offers the hover control bar on its video and audio.
 * `PowerPointViewer` provides it; outside a viewer it is on, PowerPoint's default.
 */
export const ShowMediaControlsContext = /* @__PURE__ */ createContext(true);
