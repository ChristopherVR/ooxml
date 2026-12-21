/**
 * The Home, Insert, Draw and Design tabs of `RIBBON_CONTROL_CATALOG` (split only to keep files short).
 *
 * @module render/customization/ribbon-control-catalog-core
 */
import type { TabEntry } from './ribbon-control-catalog-types';

export const CONTEXTUAL_ARRANGE_CONTROLS = {
	bringForward: 'Bring Forward',
	sendBackward: 'Send Backward',
	bringToFront: 'Bring to Front',
	sendToBack: 'Send to Back',
	flipHorizontal: 'Flip Horizontal',
	flipVertical: 'Flip Vertical',
	group: 'Group',
	ungroup: 'Ungroup',
	align: 'Align',
	mergeShapes: 'Merge Shapes',
	crop: 'Crop',
	outlineWidth: 'Outline width',
} as const;

export const RIBBON_CATALOG_CORE_TABS = {
	home: {
		clipboard: {
			label: 'Clipboard',
			controls: { paste: 'Paste', cut: 'Cut', copy: 'Copy', formatPainter: 'Format Painter' },
		},
		slides: {
			label: 'Slides',
			controls: {
				newSlide: 'New Slide',
				layout: 'Layout',
				reset: 'Reset',
				section: 'Section',
				slideTemplates: 'Slide templates (New Slide menu entry)',
			},
		},
		font: {
			label: 'Font',
			controls: {
				fontFamily: 'Font',
				fontSize: 'Font Size',
				increaseFontSize: 'Increase Font Size',
				decreaseFontSize: 'Decrease Font Size',
				clearFormatting: 'Clear All Formatting',
				bold: 'Bold',
				italic: 'Italic',
				underline: 'Underline',
				strikethrough: 'Strikethrough',
				shadow: 'Text Shadow',
				characterSpacing: 'Character Spacing',
				changeCase: 'Change Case',
				fontColor: 'Font Color',
				highlightColor: 'Text Highlight Color',
				superscript: 'Superscript',
				subscript: 'Subscript',
			},
		},
		paragraph: {
			label: 'Paragraph',
			controls: {
				bullets: 'Bullets (toggle and gallery)',
				numbering: 'Numbering (toggle and gallery)',
				decreaseIndent: 'Decrease List Level',
				increaseIndent: 'Increase List Level',
				lineSpacing: 'Line Spacing',
				alignLeft: 'Align Left',
				alignCenter: 'Center',
				alignRight: 'Align Right',
				justify: 'Justify',
				columns: 'Columns',
				textDirection: 'Text Direction',
				alignText: 'Align Text',
				convertToSmartArt: 'Convert to SmartArt',
			},
		},
		drawing: {
			label: 'Drawing',
			controls: {
				shapes: 'Shapes',
				arrange: 'Arrange',
				positionSize: 'Position & Size',
				selectionPane: 'Selection Pane',
				quickStyles: 'Quick Styles gallery',
				shapeFill: 'Shape Fill',
				shapeOutline: 'Shape Outline',
				shapeEffects: 'Shape Effects gallery',
				rotateRight: 'Rotate Right 90°',
				rotateLeft: 'Rotate Left 90°',
			},
		},
		arrange: {
			label: 'Arrange (legacy group alias)',
			controls: {
				...CONTEXTUAL_ARRANGE_CONTROLS,
				duplicate: 'Duplicate',
				delete: 'Delete',
				align: 'Align and Distribute (alias)',
				'align-left': 'Align Left',
				'align-center': 'Align Center',
				'align-right': 'Align Right',
				'align-top': 'Align Top',
				'align-middle': 'Align Middle',
				'align-bottom': 'Align Bottom',
				'distribute-horizontal': 'Distribute Horizontally',
				'distribute-vertical': 'Distribute Vertically',
			},
		},
		editing: {
			label: 'Editing',
			controls: { find: 'Find', replace: 'Replace', select: 'Select' },
		},
		addIns: { label: 'Add-ins', controls: { addIns: 'Add-ins' } },
	},
	insert: {
		slides: { label: 'Slides', controls: { newSlide: 'New Slide', reuseSlides: 'Reuse Slides' } },
		tables: { label: 'Tables', controls: { table: 'Table' } },
		images: {
			label: 'Images',
			controls: { pictures: 'Pictures', screenshot: 'Screenshot', photoAlbum: 'Photo Album' },
		},
		camera: { label: 'Camera', controls: { cameo: 'Cameo' } },
		illustrations: {
			label: 'Illustrations',
			controls: {
				shapes: 'Shapes',
				icons: 'Icons',
				threeDModels: '3D Models',
				smartArt: 'SmartArt',
				chart: 'Chart',
			},
		},
		forms: { label: 'Forms', controls: { forms: 'Forms' } },
		addIns: { label: 'Add-ins', controls: { getAddIns: 'Get Add-ins', myAddIns: 'My Add-ins' } },
		links: {
			label: 'Links',
			controls: { zoom: 'Zoom', link: 'Link', action: 'Action button' },
		},
		comments: { label: 'Comments', controls: { comment: 'Comment' } },
		text: {
			label: 'Text',
			controls: {
				textBox: 'Text Box',
				headerFooter: 'Header & Footer',
				wordArt: 'WordArt',
				dateTime: 'Date & Time',
				slideNumber: 'Slide Number',
				object: 'Object',
				field: 'Date & Time and Slide Number (deprecated alias: use dateTime and slideNumber)',
			},
		},
		symbols: { label: 'Symbols', controls: { equation: 'Equation', symbol: 'Symbol' } },
		media: {
			label: 'Media',
			controls: { media: 'Video', audio: 'Audio', screenRecording: 'Screen Recording' },
		},
	},
	draw: {
		tools: {
			label: 'Drawing Tools',
			controls: {
				select: 'Select',
				pen: 'Pen',
				highlighter: 'Highlighter',
				freeform: 'Freeform',
				eraser: 'Eraser',
				penColor: 'Pen colour',
				penWidth: 'Pen width',
			},
		},
		selection: { label: 'Select', controls: { lasso: 'Lasso Select' } },
		pens: {
			label: 'Pen presets',
			controls: {
				type: 'Pen type',
				add: 'Add Pen',
				presets: 'Pen presets',
				remove: 'Remove preset',
			},
		},
		convert: {
			label: 'Convert',
			controls: { inkToShape: 'Ink to Shape', inkToMath: 'Ink to Math' },
		},
		guides: { label: 'Guides', controls: { ruler: 'Ruler', angle: 'Ruler angle' } },
		replay: {
			label: 'Ink Replay',
			controls: {
				start: 'Ink Replay',
				play: 'Play or pause',
				seek: 'Replay position',
				close: 'Close replay',
			},
		},
	},
	design: {
		themes: {
			label: 'Themes',
			controls: {
				gallery: 'Themes (inline gallery)',
				browseThemes: 'Themes gallery',
				editTheme: 'Edit theme',
			},
		},
		variants: {
			label: 'Variants',
			controls: {
				gallery: 'Variants (inline gallery)',
				colors: 'Variants: Colors gallery',
				fonts: 'Variants: Fonts gallery',
				effects: 'Variants: Effects gallery',
				backgroundStyles: 'Variants: Background Styles gallery',
			},
		},
		customize: {
			label: 'Customize',
			controls: { slideSize: 'Slide Size', formatBackground: 'Format Background' },
		},
		designer: { label: 'Designer', controls: { designIdeas: 'Design Ideas' } },
	},
} as const satisfies Readonly<Record<string, TabEntry>>;
