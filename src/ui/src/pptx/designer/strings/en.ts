/** The texts of the Designer pane. `{...}` are filled in; the families and reasons are named as in `ooxml-core/pptx/designer`. */
export const strings = {
	title: 'Designer',
	loading: 'Looking for ideas...',
	more: 'Show more ideas',
	ideas: 'Design ideas',
	position: '{name}, idea {index} of {count}',
	found: 'Design ideas: {count}',
	applied: 'Design applied',
	from: 'Ideas from {provider}',
	sent: 'The text of this slide is sent to {provider}.',
	providerFailed: '{provider} did not answer.',
	accentLine: 'Accent line',
	titleBand: 'Title band',
	titlePanel: 'Title panel',
	pictureFull: 'Full-slide picture',
	pictureHalf: 'Picture on one half',
	pictureStrip: 'Picture strip',
	pictureGrid: 'Picture grid',
	listColumns: 'Text in columns',
	listSmartArt: 'List as SmartArt',
	process: 'Process as SmartArt',
	timeline: 'Timeline as SmartArt',
	provider: 'Suggested design',
	empty: 'Add a title, a list or a picture to get design ideas.',
	tooMuchContent:
		'There is too much on this slide for design ideas. Try a title with one list, picture, table or chart.',
	drawnShapes: 'Design ideas leave slides with drawn shapes, lines or extra text boxes alone.',
	unsupportedContent:
		'This slide has content that design ideas cannot arrange, such as a turned picture, a video or a 3D model.',
	tooManyPictures: 'Design ideas work with up to {count} pictures.',
	pictureTooSmall: 'Use pictures of at least {size} by {size} pixels to get design ideas.',
	locked: 'Something on this slide is locked, so it cannot be arranged.',
	noFit: 'No design fits the content of this slide.',
	stopped: 'No ideas were found in time.',
	readOnly: 'This presentation cannot be edited.',
	othersHere:
		'Someone else is on this slide. Design ideas come back when you are the only one here.',
};

export type DesignerStrings = Record<keyof typeof strings, string>;
