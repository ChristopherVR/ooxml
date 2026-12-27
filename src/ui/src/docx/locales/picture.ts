import { pictureFormatStrings } from 'ooxml-core/i18n';

export const transparencies = [0, 15, 30, 50, 65, 80, 95];
export const lineWeights = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

/** Word's own Picture Format labels; the ones it shares with Excel are `pictureFormatStrings`. */
const WORD_LABELS = [
	'Weight',
	'Transparency',
	'Grayscale',
	'Black and White',
	'Sepia',
	'Remove Background',
	'Picture Look…',
	'Reset Picture & Size',
	'No Effects',
	'No Outline',
	'Picture Border options',
	'Picture border weight',
	'Picture height (inches)',
	'Picture width (inches)',
	'Change Picture',
	'Compress Pictures',
	'From a File…',
	'From Clipboard',
	'Choose a PNG, JPEG or GIF picture.',
	'The picture is too large to use.',
	'The clipboard has no picture.',
	'A picture could not be pasted: copy it again.',
	'Notes, comments and pictures could not be pasted: check your network connection, then paste again.',
	'A drawing could not be pasted: this editor cannot make a complete copy of it.',
	'Brightness',
	'Contrast',
] as const;
export type PictureFormatLabel = keyof typeof pictureFormatStrings | (typeof WORD_LABELS)[number];
const FORMAT_LABELS = [
	...Object.keys(pictureFormatStrings),
	...WORD_LABELS,
] as PictureFormatLabel[];

/** The Picture Format tab, its Crop commands and the Format Picture crop fields. Keys are the English UI text. */
export const cropStrings = {
	'tab.picture-format': 'Picture Format',
	'Crop (%)': 'Crop (%)',
	'Crop from (in)': 'Crop from (in)',
	'Crop to Shape': 'Crop to Shape',
	'Aspect Ratio': 'Aspect Ratio',
	'The crop must leave part of the picture showing.':
		'The crop must leave part of the picture showing.',
	'Cropping is unavailable for legacy VML pictures.':
		'Cropping is unavailable for legacy VML pictures.',
	'This edit is unavailable for legacy VML pictures.':
		'This edit is unavailable for legacy VML pictures.',
} as const;
export const enPicture = {
	...(Object.fromEntries([
		...FORMAT_LABELS.map((label) => [label, label]),
		...transparencies.map((n) => [`${n}%`, `${n}%`]),
		...lineWeights.map((n) => [`${n} pt`, `${n} pt`]),
	]) as Record<PictureFormatLabel, string>),
	...cropStrings,
};
/** Crop > Aspect Ratio's choices read the same in every language. */
export const aspectRatioLabels = {
	'1:1': '1:1',
	'2:3': '2:3',
	'3:4': '3:4',
	'3:5': '3:5',
	'4:5': '4:5',
	'3:2': '3:2',
	'4:3': '4:3',
	'5:3': '5:3',
	'5:4': '5:4',
	'16:9': '16:9',
	'16:10': '16:10',
} as const;
