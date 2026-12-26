/**
 * What writes an edited diagram back into the parts it came from. Only a save of a deck with a
 * diagram needs it, so the runtime loads it then and an opened deck does not pay for it.
 */
export {
	withoutDeletedDiagramNodes,
	withoutDiagramPresentation,
} from '../../../../diagram/write/remove-points';
export { writeDiagramDirection } from '../../../../diagram/write/direction';
export { applySmartArtColorTransform } from './smartart-colors-builder';
export { mergeSmartArtConnectionXml } from './smartart-connection-merge';
export {
	restoreSmartArtTransitions,
	synthesizeNewSmartArtStructuralPoints,
} from './smartart-node-synthesis';
export { applySmartArtQuickStyle } from './smartart-quick-style-builder';
export { applySmartArtChrome } from './smartart-save-chrome';
export {
	applySmartArtDefinitionIdentity,
	smartArtDefinitionPartXml,
} from './smartart-save-definitions';
export { mergeSmartArtPointXml, unreadSmartArtNodeIds } from './smartart-point-merge';
export { applySmartArtNodeCoherent3DOff } from './smartart-style-xml';
