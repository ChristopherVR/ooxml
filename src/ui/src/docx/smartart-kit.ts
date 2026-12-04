// Everything Word's SmartArt needs that brings the SmartArt engine (`ooxml-core/diagram`): the
// drawing of a diagram, the Insert SmartArt dialog, the SmartArt Design commands, the text pane
// and the SmartArt Design gallery states. Loaded by `smartart-loader.ts` on first use (a document
// shows a diagram, or a SmartArt command runs), so a document without SmartArt never downloads it.
export { SmartArtController } from './smartart-controller';
export { registerSmartArt, renderSmartArtView } from './smartart-view';
export { pickSmartArtFormat, syncSmartArtFormatGalleries } from './smartart-format-galleries';
