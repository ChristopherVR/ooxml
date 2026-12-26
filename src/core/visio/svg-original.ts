/**
 * The page's relationship to the SVG a PNG picture was drawn from. Desktop Visio shows an SVG media
 * part blank, so the shape refers to the PNG and the page keeps the original under this id, which
 * no shape names: [MS-VSDX] (Page XML Part) has other relationships of a page ignored. This viewer
 * draws the SVG; a program that drops it on saving leaves an ordinary PNG picture.
 */
export const svgRelationshipId = (pictureId: string): string => `${pictureId}Svg`;
