// The Home tab's text dialogs, loaded together on first use: they share their lazy strings, and
// each file of its own would lengthen the preload list every suite screen downloads.
export { createPhoneticGuideDialog } from './phonetic-guide-dialog';
export { createTextEffectsDialog } from './text-effects-dialog';
