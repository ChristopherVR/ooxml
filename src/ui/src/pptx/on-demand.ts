/**
 * The commands that load on first use, as one module. Import it only through
 * `on-demand-loader.ts`: a static import would put all of this in every page.
 *
 * @module on-demand
 */
export { startTableDrawTool } from './dom/table-draw-tool';
export { convertTextToSmartArt } from './render/ribbon-galleries/convert-to-smartart';
export { tableStrokePatch } from './render/ribbon-galleries/table-draw-stroke';
export { TABLE_EFFECTS_GALLERY } from './render/ribbon-galleries/table-effects-gallery';
export { pickSmartArtLayout } from './web-components/convert-to-smartart-dialog';
export { NotesPageBody } from './web-components/notes-page-body';
export {
	downloadPhotoAlbum,
	pickPhotoAlbum,
	pickReuseSlides,
} from './web-components/ribbon-deck-insert';
export { recordCameraClip } from './web-components/record-camera-clip';
export { pickScreenRecording } from './web-components/ribbon-screen-recording';
export { recordAudioClip } from './web-components/record-audio-clip';
export { pickLocalObject } from './web-components/ribbon-local-object';
export { pickRibbonZoom } from './web-components/ribbon-zoom-picker';
export { createPdfExportDialogView } from './web-components/pdf-export-dialog-view';
