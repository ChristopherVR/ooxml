import type { DocumentView, OutlineAction } from './document-views';
import type { TableCommand } from './table-commands';
import type { TableTabAction } from './table-ribbon';
import type { MultilingualAction } from './multilingual-ribbon';
import type { ReviewDisplayMode } from './review-display';
import type { DiagramFormatChange } from 'ooxml-core/diagram';
import type { ThemeColorReference } from 'ooxml-core/docx';

/** Every command the ribbon can raise, dispatched as a `ribbon-action` event. */
export type RibbonAction =
	| { type: 'documentDesign'; menu: import('./design-ribbon-controls').DesignMenu }
	| { type: 'mailings'; key: import('./mailings-ribbon').MailingsCommand }
	| { type: 'references'; key: import('./references-ribbon').ReferencesCommand }
	| { type: 'smartArtFormat'; change: DiagramFormatChange }
	| { type: 'help' }
	| { type: 'accessibility' }
	| { type: 'macros' }
	| {
			type: 'format';
			key:
				| 'bold'
				| 'italic'
				| 'underline'
				| 'strike'
				| 'superscript'
				| 'subscript'
				| 'characterBorder';
	  }
	| { type: 'history'; key: 'undo' | 'redo' }
	| { type: 'align'; value: 'left' | 'center' | 'right' | 'justify' }
	| {
			type: 'font';
			key: 'family' | 'size' | 'color' | 'highlight';
			value: string;
			/** For a Theme Colors pick: the theme reference stored with the colour. */
			theme?: ThemeColorReference;
	  }
	| { type: 'clear' }
	| { type: 'table'; rows?: number; columns?: number }
	| { type: 'tablePicker' }
	| { type: 'clipboard'; key: 'cut' | 'copy' | 'paste'; plainText?: boolean }
	| { type: 'underline'; value: import('./font-format').UnderlineKind }
	| { type: 'underlineColor'; value: string; theme?: ThemeColorReference }
	| { type: 'fontStep'; direction: 'grow' | 'shrink' }
	| { type: 'insertBreak'; kind: 'page' | 'column' }
	| { type: 'tableEdit'; key: TableCommand }
	| TableTabAction
	| {
			type: 'page';
			key:
				| 'margin'
				| 'orientation'
				| 'columns'
				| 'numberFormat'
				| 'numberStart'
				| 'titlePage'
				| 'verticalAlign'
				| 'lineNumbers'
				| 'size';
			value: string;
	  }
	| { type: 'sectionBreak'; kind: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' }
	| { type: 'evenOddHeaders' }
	| { type: 'pageColor'; value: string; theme?: ThemeColorReference }
	| { type: 'hyphenation'; value: string }
	| { type: 'suppressLineNumbers' }
	| {
			type: 'paragraph';
			key: 'indent' | 'spacingBefore' | 'spacingAfter' | 'lineSpacing';
			value: string;
	  }
	| { type: 'zoom'; value: number }
	| {
			type: 'list';
			key:
				| 'bullet'
				| 'number'
				| 'multilevel'
				| 'outline'
				| 'headings'
				| 'article'
				| 'roman'
				| 'increaseLevel'
				| 'decreaseLevel'
				| 'remove';
	  }
	| { type: 'view'; value: DocumentView }
	| OutlineAction
	| { type: 'print' }
	| MultilingualAction
	| { type: 'search'; focus?: 'find' | 'replace' }
	| { type: 'changeCase'; value: 'sentence' | 'lower' | 'upper' | 'title' | 'toggle' }
	| { type: 'formatPainter' }
	| { type: 'ruler' }
	| { type: 'coverPage' }
	| { type: 'sort'; order: 'ascending' | 'descending' }
	| { type: 'goTo' }
	| { type: 'selectObjects' }
	| { type: 'addText'; level: 0 | 1 | 2 | 3 }
	| { type: 'blankPage' }
	| { type: 'readAloud' }
	| { type: 'gridlines' }
	| { type: 'hideInk' }
	| { type: 'navigation' }
	| { type: 'shading'; value: string; theme?: ThemeColorReference }
	| {
			type: 'borders';
			preset:
				| 'none'
				| 'bottom'
				| 'top'
				| 'left'
				| 'right'
				| 'all'
				| 'outside'
				| 'insideH'
				| 'insideV'
				| 'horizontal';
	  }
	| {
			type: 'pageNumber';
			position: 'top' | 'bottom';
			align: 'left' | 'center' | 'right';
			style?: 'plain' | 'pageOfTotal';
	  }
	| {
			type: 'headerFooter';
			kind: 'header' | 'footer';
			slot?: 'default' | 'first' | 'even';
			design?: import('ooxml-core/docx').HeaderFooterDesign;
	  }
	| { type: 'headerFooterRemove'; kind: 'header' | 'footer' }
	| { type: 'headerFooterEdit'; kind: 'header' | 'footer' }
	| { type: 'quickPart'; command: QuickPartCommand }
	| { type: 'insertParts'; kind: InsertPartsKind }
	| { type: 'headerFooterLink' }
	| { type: 'headerFooterClose' }
	| { type: 'headerFooterNavigate'; target: 'header' | 'footer' | 'previous' | 'next' }
	| { type: 'headerFooterPosition'; kind: 'header' | 'footer'; inches: number }
	| {
			type: 'formatDialog';
			kind: import('./format-dialogs').FormatDialogKind;
	  }
	| { type: 'indent'; side: 'left' | 'right'; inches: number }
	| { type: 'zoomFit'; mode: 'actual' | 'width' | 'page' | 'pages' }
	| { type: 'wordCount' }
	| { type: 'spelling' }
	| { type: 'proofing'; command: 'thesaurus' | 'translate' }
	| { type: 'insertSymbol'; value: string }
	| { type: 'openSymbolGallery' }
	| { type: 'dropCap'; value: 'none' | 'drop' | 'margin' }
	| { type: 'insertDateTime'; value: 'long' | 'short' | 'time' | 'datetime' }
	| { type: 'showMarks' }
	| { type: 'selectAll' }
	| {
			type: 'review';
			key:
				| 'trackChanges'
				| 'acceptOne'
				| 'rejectOne'
				| 'acceptAll'
				| 'rejectAll'
				| 'acceptShown'
				| 'rejectShown'
				| 'acceptFormatting'
				| 'rejectFormatting'
				| 'previous'
				| 'next';
	  }
	| { type: 'reviewDisplay'; value: ReviewDisplayMode }
	| { type: 'compareDocuments'; combine?: true }
	/** Show Markup: `formatting`, `all-reviewers` or `author:<name>` toggles what is marked. */
	| { type: 'reviewMarkup'; value: string }
	| { type: 'comments'; key: 'toggle' | 'add' | 'delete' | 'previous' | 'next' }
	| { type: 'insertPicture' }
	| { type: 'insertScreenshot'; clip: boolean }
	| { type: 'insertIcon' }
	| { type: 'insertLocalDrawing'; kind: 'model3d' | 'object' }
	/** Edit Object: the embedded Office file that is selected. */
	| { type: 'openObject' }
	| { type: 'officeAddIns'; mode: 'getAddIns' | 'myAddIns' }
	| { type: 'insertWordArt' }
	/** Bullets > Picture bullet...: choose an image file and start a list that draws it. */
	| { type: 'pictureBullet' }
	| { type: 'shapePicker' }
	| { type: 'insertSmartArt' }
	| {
			type: 'smartArt';
			key:
				| 'addAfter'
				| 'addBefore'
				| 'addAbove'
				| 'addBelow'
				| 'promote'
				| 'demote'
				| 'moveUp'
				| 'moveDown'
				| 'textPane'
				| 'changeLayout';
	  }
	| { type: 'drawShape'; preset: string }
	/** The Draw tab: tools, the pen gallery, Draw with Touch, Ink to Shape and Math, Ink Replay. */
	| { type: 'draw'; key: 'tool'; value: 'select' | 'lasso' | 'eraser' }
	| { type: 'draw'; key: 'pen' | 'removePen'; index: number }
	| { type: 'draw'; key: 'addPen'; value: 'pen' | 'pencil' | 'highlighter' }
	| { type: 'draw'; key: 'penColor'; value: string }
	| { type: 'draw'; key: 'thickness'; value: number }
	| { type: 'draw'; key: 'touch' | 'ruler' | 'inkToShape' | 'inkToMath' | 'replay' }
	| {
			type: 'shape';
			key: 'fill' | 'outline' | 'weight' | 'width' | 'height' | 'wrap';
			value: string | number;
	  }
	| { type: 'chart'; key: 'legend'; value: string }
	| { type: 'chart'; key: 'addElement'; value: string }
	| { type: 'chart'; key: 'switchRowColumn' }
	/** A pick in the Chart Styles, Change Colors or Quick Layout gallery. */
	| {
			type: 'chart';
			key: 'design';
			gallery: import('./chart-design-galleries').ChartDesignGalleryKind;
			item: string;
	  }
	/** Format Selection: the docked chart Format pane, on `target` (`chartArea` by default). */
	| { type: 'chart'; key: 'format'; target?: string }
	| { type: 'insertEquation'; id: import('ooxml-core/docx/ui').GalleryEquation['id'] }
	/** The Equation tab and Insert > Equation > Insert New Equation (Alt+=). */
	| { type: 'equation'; key: import('./equation-tab').EquationCommand; value?: string }
	| {
			type: 'insertContentControl';
			value:
				| 'richText'
				| 'text'
				| 'checkbox'
				| 'dropDownList'
				| 'comboBox'
				| 'date'
				| 'repeatingSection'
				| 'picture'
				| 'docPartList';
	  }
	/** Adds an item beside the repeating section item at the caret, or deletes it. */
	| { type: 'repeatingItem'; key: import('ooxml-core/docx/ui').SectionItemEdit }
	/** Choose the picture of the selected picture content control. */
	| { type: 'controlPicture' }
	/** Choose the building block of the gallery content control at the caret. */
	| { type: 'controlGallery' }
	| { type: 'formatPicture' }
	/** Picture Format: Wrap Text (a `DrawingWrap`) or Crop (the Format Picture crop fields). */
	| { type: 'arrange'; key: string; value: string }
	| { type: 'picture'; key: 'wrap'; value: string }
	| { type: 'picture'; key: 'crop' }
	/** Crop > Crop to Shape (the shape gallery) and Crop > Aspect Ratio (`width:height`). */
	| { type: 'picture'; key: 'cropToShape' }
	| { type: 'picture'; key: 'aspectRatio'; value: string }
	| { type: 'picture'; key: 'graphicsFill' }
	| { type: 'picture'; key: 'changePicture'; value: 'file' | 'clipboard' }
	| { type: 'picture'; key: 'compress' }
	/** Dialogs and commands that need the picture's image (`picture-look.ts`). */
	| { type: 'picture'; key: 'look' | 'removeBackground' | 'resetSize' }
	| { type: 'picture'; key: 'format'; edit: import('ooxml-core/docx').PictureFormatEdit }
	| { type: 'link' }
	| { type: 'characterStyle'; value: string }
	| { type: 'showHidden' }
	| { type: 'thumbnails' }
	| { type: 'insertNote'; kind: 'footnote' | 'endnote' }
	/** Convert Notes, or Convert to Endnote/Footnote on one note. */
	| { type: 'convertNotes'; selection: import('ooxml-core/docx').NoteSelection }
	| {
			type: 'toc';
			key: 'insert' | 'update' | 'remove' | 'fields' | 'figures' | 'updateFigures';
			levels?: number;
			label?: string;
			/** With `fields`: only the fields of the selection (Update Field, F9). */
			selection?: true;
	  };

export type InsertPartsKind =
	| 'signatureSetup'
	| 'saveQuickPart'
	| 'buildingBlocks'
	| 'fieldDialog'
	| 'onlineVideo'
	| 'sign';

/** Insert > Quick Parts: a document property or a gallery entry (the dialogs are `formatDialog`s). */
export type QuickPartCommand =
	| { kind: 'property'; id: import('ooxml-core/docx').DocumentPropertyId }
	| {
			kind: 'entry';
			key: string;
			/** Which of the entries with this key, from 0 (the default). */
			nth?: number;
			/** From the shared building blocks, not the document. */ shared?: true;
	  };
