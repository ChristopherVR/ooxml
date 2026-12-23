/**
 * resource-fields.ts: which values of the model are the address of something a browser fetches.
 * The rule is the role a field's name states, not a list of fields, so one added to the model later
 * is known from the day it is parsed or shared.
 */

/** `imagePath`, `svgData`, `fillImageUrl`, `posterImage`, a table style picture's `path`, ... */
export const RESOURCE_FIELD = /(?:path|data|url|image|src)$/iu;

/** `pictureUrls` of a diagram, `pictureSources` of a chart: one picture address to a key. */
const PICTURE_MAP = /(?:picture|image)(?:url|src|source)s$/iu;

/** The field name that stands for each value of a map of pictures. */
export const PICTURE_MAP_ENTRY = 'pictureUrl';

/**
 * Whether `field` holds a map of pictures. Its keys are names of parts or relationships, which the
 * file or another person chose, so they say nothing about the values: every one is an address.
 */
export const isPictureMap = (field: string): boolean => PICTURE_MAP.test(field);
