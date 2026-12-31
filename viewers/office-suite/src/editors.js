/** UI adapters only: parsing, editing and serialization stay in the existing engines. */
import { onTheme, currentTheme, setThemeMode } from './themes.js';
import { editorColors, applyOfficeTheme } from './theme-tokens.js';
import { setEditorReadOnly } from './editor-read-only.js';
import { cloudReadOnly } from './cloud-files.js';
import { download } from './ui.js';
import { previewRefusal, reportSuiteError } from './errors.js';
import { editorGoogleFonts } from './font-downloads.js';
import {
	authorName,
	editorLocale,
	editorRadius,
	onSettings,
	ribbonShown,
	settings,
} from './settings.js';
import { onPerson, personName } from './identity.js';
import { currentProfile, onProfile } from './profile-state.js';
import { wordDesignPreferences } from './word-design-preferences.js';
import { wordBuildingBlocks } from './word-building-blocks.js';
import { setOfficeAddInPreferences } from 'ooxml-ui/suite';

const author = (prefs) => authorName(personName(), prefs);

/** Settings > View, Language and General for Word, Excel and Visio (all live). */
function applyEditorSettings(element, kind, prefs, keys) {
	const has = (key) => !keys || keys.includes(key);
	const locale = editorLocale(prefs);
	if (has('locale') && (locale || keys)) {
		// Back to "each app's own choice": English, as the editors start.
		if (kind === 'vsdx') element.setAttribute('locale', locale ?? 'en');
		else element.locale = locale ?? 'en';
	}
	if (has('showRibbon') || has('layout')) element.showToolbar = ribbonShown(prefs);
	if (has('authorName')) {
		const name = author(prefs);
		if (kind === 'docx' && (name || keys)) element.reviewAuthor = name ?? '';
		if (kind === 'xlsx' && (name || keys)) element.authorName = name ?? '';
	}
	if (kind === 'docx' && has('showWordThumbnails'))
		element.showThumbnails = prefs.showWordThumbnails;
	if (kind === 'xlsx' && has('showFormulaBar')) element.showFormulaBar = prefs.showFormulaBar;
}
export function preloadEditor(kind) {
	const loaders = {
		pptx: () => import('pptx-vanilla-viewer'),
		// The Word editor without its collaboration stack: the suite shares through Teams and cloud
		// links, so a document never needs Yjs here (`prepareDocxCollaboration` loads it if one does).
		docx: () => import('ooxml-ui/docx/editor'),
		xlsx: () => import('ooxml-ui/xlsx'),
		vsdx: () => import('ooxml-ui/visio'),
	};
	return loaders[kind]?.();
}
/** File commands the suite handles itself, for every editor (Visio raises only these). */
export const SUITE_FILE_COMMANDS = new Set(['save', 'new', 'open', 'share', 'close']);
/** Commands that carry a generated or embedded file (`fileName`, `bytes`) to open as a new session. */
export const OPEN_BYTES_COMMANDS = new Set(['openMergedDocument', 'openEmbeddedDocument']);

/**
 * What an editor showing the assistant's suggestions cannot do: every way its own commands take
 * the document out of the suite (Save As, Export, Download, Print, Share and Copy, in each
 * product's File tab, ribbon, menus and shortcuts). Save stays and goes to the suite, which
 * refuses it while the suggestions show.
 */
const PREVIEW_CAPABILITIES = Object.freeze({
	export: false,
	print: false,
	share: false,
	copy: false,
});

/** Resolves once a Visio controller has no edit or load in progress. */
function settled(controller) {
	return new Promise((resolve) => {
		// `subscribe` calls back at once with the current state, before it returns `stop`.
		const stop = controller.subscribe((state) => {
			if (state.edit.busy || state.loading) return;
			resolve();
			queueMicrotask(() => stop());
		});
	});
}

/**
 * Mounts the editor for `doc` in `host`. `changed` runs after an edit, `command` takes over the
 * file commands and `moved` runs when the slide or page in view, or the selection's formatting,
 * changes. A long presentation can be edited before all of it has loaded: `editable` then gets the
 * editor early, while the returned promise still waits for the whole document. The returned object
 * carries `view`, what the Simple view command bar drives: `undo`, `redo`, `go(index)`
 * (PowerPoint, Visio) and `state()`, one snapshot of
 * `{ canUndo, canRedo, position?, format? }`. Each is the editor's own public API.
 */
function mountAddInPreferences(host) {
	let profileId;
	const stop = onProfile(({ id }) => {
		if (id === profileId) return;
		profileId = id;
		const preferences = async () => {
			const { officeAddInPreferences } = await import('./office-add-in-preferences.js');
			return officeAddInPreferences(id);
		};
		setOfficeAddInPreferences(host, {
			read: async (product) => (await preferences()).read(product),
			write: async (product, manifestId, bytes) =>
				(await preferences()).write(product, manifestId, bytes),
		});
	});
	return () => {
		stop();
		setOfficeAddInPreferences(host, null);
	};
}

export async function mountEditor(
	host,
	doc,
	changed,
	command,
	moved = () => {},
	recovery,
	editable = () => {},
) {
	let accessReadOnly = cloudReadOnly(doc);
	// Word, Excel and Visio announce New, Open and Save as the cancelable `file-command` event
	// (`ooxml-core/embedding`); the suite takes them over so files stay in its profile storage.
	// All editors open an embedded file with it.
	host.addEventListener('file-command', (event) => {
		const { detail } = event;
		// Word announces a named Save after Save As. Let its writer deliver
		// those bytes to storage instead of saving over the library item.
		if (doc.kind === 'docx' && detail.command === 'save' && detail.fileName) return;
		if (OPEN_BYTES_COMMANDS.has(detail.command) || SUITE_FILE_COMMANDS.has(detail.command)) {
			event.preventDefault();
			// Native custom-element events are fire-and-forget; the suite callback reports failures.
			void Promise.resolve()
				.then(async () =>
					// Excel's New from a template: a file of its own in a new tab, like a blank one.
					detail.command === 'new' && detail.document
						? command('openMergedDocument', await detail.document())
						: command(detail.command, detail),
				)
				.catch(() => {});
		}
	});
	if (doc.kind === 'pptx') {
		const [{ createPptxViewer }, { mountPresentation }, presentationSavedFormat] =
			await Promise.all([
				import('pptx-vanilla-viewer'),
				import('./powerpoint-editor.js'),
				// Named in the callback: the bundler then keeps this one export, not all of the module's.
				import('ooxml-ui/pptx').then(({ presentationSavedFormat: format }) => format),
			]);
		return mountPresentation({
			host,
			doc,
			changed,
			command,
			moved,
			recovery,
			editable,
			mountAddInPreferences,
			previewCapabilities: PREVIEW_CAPABILITIES,
			createPptxViewer,
			presentationSavedFormat,
		});
	}
	let element;
	// A rename while the file is open also names later loads, such as a restored version.
	let fileName = doc.name;
	if (doc.kind === 'docx') {
		(await import('ooxml-ui/docx/editor')).registerDocxEditor();
		element = document.createElement('docx-editor');
		element.wordDesignPreferences = wordDesignPreferences();
		element.buildingBlocksStore = wordBuildingBlocks(currentProfile().id);
	} else if (doc.kind === 'xlsx') {
		(await import('ooxml-ui/xlsx')).defineXlsxEditor();
		element = document.createElement('xlsx-editor');
	} else {
		(await import('ooxml-ui/visio')).registerVisioViewer();
		element = document.createElement('visio-viewer');
	}
	if (doc.kind !== 'vsdx') element.fileName = doc.name;
	if (recovery)
		element.storage = {
			...recovery,
			async save(bytes, meta) {
				if (meta.isAutomatic) return recovery.saveLive(bytes, meta);
				if (meta.reason !== 'saveAs') return command('save');
				if (host.hasAttribute('data-preview')) throw previewRefusal(doc.name);
				download({ bytes, name: meta.fileName });
				return { keepOriginal: true };
			},
		};
	// Settings > Fonts: missing fonts download for every app, read when a document loads.
	element.googleFonts = editorGoogleFonts();
	const stopTheme = onTheme((theme) => {
		applyOfficeTheme(element, theme);
		if (doc.kind !== 'vsdx') {
			element.theme = theme.mode;
			element.themeColors = {
				...editorColors(theme),
				// The selection outline and header text follow the accent and its ink through
				// `primary` and `primaryInk`; only the selected header's fill is set here.
				...(doc.kind === 'xlsx' ? { headerActiveBg: editorColors(theme).accent } : {}),
				radius: editorRadius(),
			};
		}
	});
	const observer = new MutationObserver(() => {
		const mode = element.getAttribute('theme');
		if (['light', 'dark'].includes(mode) && mode !== currentTheme().mode) setThemeMode(mode);
	});
	observer.observe(element, { attributes: true, attributeFilter: ['theme'] });
	const stopAddIns = doc.kind === 'vsdx' ? undefined : mountAddInPreferences(host);
	host.append(element);
	applyEditorSettings(element, doc.kind, settings());
	const stopSettings = onSettings((next, keys) => {
		applyEditorSettings(element, doc.kind, next, keys);
		if (doc.kind === 'docx' && keys.includes('rememberWordDesign'))
			element.wordDesignPreferences = wordDesignPreferences();
	});
	const stopPerson = onPerson(() =>
		applyEditorSettings(element, doc.kind, settings(), ['authorName']),
	);
	setEditorReadOnly(element, doc.kind, accessReadOnly);
	// Visio opens at 100%; fit the page to the canvas once it has a layout, as the Visio demo does.
	const fit = () =>
		doc.kind === 'vsdx' && requestAnimationFrame(() => element.isConnected && element.fit());
	await element.load(doc.bytes, doc.name);
	// Opens reject through the suite's command; later editor commands have their own error events.
	const errorEvent = doc.kind === 'xlsx' ? 'workbook-error' : 'document-error';
	element.addEventListener(errorEvent, (event) => {
		if (!host.isConnected) return;
		// Visio lets an embedding take over its file-error announcement.
		if (doc.kind === 'vsdx') event.preventDefault();
		reportSuiteError(doc.kind === 'xlsx' ? event.detail?.error : event.detail, undefined, {
			// Excel shows an alert for active-workbook command errors; keep one live announcement.
			announce: doc.kind !== 'xlsx' || host.hidden,
		});
	});
	fit();
	element.addEventListener('live-status', (event) =>
		recovery?.liveStatus?.(event.detail, !element.dirty),
	);
	for (const name of ['document-change', 'workbook-change'])
		element.addEventListener(name, (event) => {
			// Visio reports its own save (`markClean`, called after the suite saves) as a change.
			if (event.detail?.kind !== 'save') changed();
		});
	// Selection and formatting changes that do not edit the document still move the bar's state.
	let selection = null;
	if (doc.kind === 'xlsx')
		element.addEventListener('selection-change', (event) => {
			selection = event.detail;
			moved();
		});
	const stopState = doc.kind === 'docx' ? element.subscribeEditorState(moved) : undefined;
	let stop;
	if (doc.kind === 'vsdx') {
		let previous = element.controller.state.edit;
		let page = element.controller.state.pageIndex;
		stop = element.controller.subscribe((state) => {
			// An edit in progress, or one the editor refused, changes the edit state but not the
			// drawing: only the bar's undo and busy state follow it. Applied edits, undo and redo
			// arrive as `document-change` above.
			if (state.edit !== previous) {
				previous = state.edit;
				moved();
			}
			if (state.pageIndex !== page) {
				page = state.pageIndex;
				moved();
			}
		});
	}
	return {
		save: async (options) => {
			if (element.requiresSavePassword)
				throw new Error(
					'Set a password under File > Info before saving this encrypted workbook. Use Save As to download an unencrypted copy.',
				);
			if (element.commitEdit && !element.commitEdit())
				throw new Error('Finish the current cell edit before saving.');
			if (doc.kind === 'vsdx') return (await element.saveDrawing()).bytes;
			// Word says again what an exported copy does not have when it saves the file itself.
			return doc.kind === 'docx' ? element.saveBytes(options) : element.saveBytes();
		},
		requiresMacroCopy: () => element.requiresMacroCopy,
		requiresConversionCopy: () => element.requiresConversionCopy,
		requiresRecoveryCopy: () => element.requiresRecoveryCopy,
		requiresSignatureCopy: () => element.requiresSignatureCopy,
		savedExtension: () => element.macroSaveExtension,
		load: async (bytes) => {
			await element.load(bytes, fileName);
			fit();
		},
		rename: (name) => {
			fileName = name;
			if (doc.kind !== 'vsdx') element.fileName = name;
		},
		clean: (name) => {
			if (name && doc.kind !== 'vsdx') element.fileName = name;
			element.markClean?.();
		},
		// Puts the cursor in the active cell, as Excel does when a workbook opens.
		focus: () => {
			if (doc.kind === 'xlsx') element.focusGrid();
		},
		/**
		 * Notes where the user is: the sheet and cells, the caret or the page. The returned function
		 * goes back there after a reload, and into the document when `focus` says it had focus.
		 */
		keep() {
			if (doc.kind === 'xlsx') {
				const at = selection;
				return (focus) => {
					try {
						if (at) {
							element.setActiveSheet(at.sheet);
							element.select(at.ref);
						}
					} catch {
						// The sheet or cells are gone from the new file; the workbook's own selection stays.
					}
					if (focus) element.focusGrid();
				};
			}
			if (doc.kind === 'docx') {
				const range = element.getTextSelection();
				return (focus) => focus && element.focusText(range);
			}
			const page = element.pageIndex;
			return () => {
				if (page < (element.controller.state.document?.pages.length ?? 0)) element.pageIndex = page;
			};
		},
		/** What is selected, as the assistant's places in a file (ai/selection.js); null for nothing. */
		selected() {
			if (doc.kind === 'docx') {
				const at = element.getSelectionRange();
				if (!at?.text.trim()) return null;
				const text = at.text.slice(0, 20_000);
				return { from: at.start.paragraphId, to: at.end.paragraphId, text };
			}
			if (doc.kind === 'xlsx') {
				const sheetIndex = element.activeSheet;
				const sheet = element.workbook?.sheets[sheetIndex]?.name;
				return sheet ? { sheetIndex, sheet, range: element.getSelection() } : null;
			}
			const shapes = element.controller.state.selectedShapes;
			return shapes.length
				? { pageId: shapes[0].pageId, shapeIds: shapes.map((shape) => shape.id) }
				: null;
		},
		// While the assistant previews a change the drawing is read-only (Visio's canEdit is off), so
		// nothing is edited during a review; Discard reloads the stored file and Apply saves the preview.
		readOnly: (on) => setEditorReadOnly(element, doc.kind, on || accessReadOnly),
		setCloudReadOnly: (on) => {
			accessReadOnly = on;
			setEditorReadOnly(element, doc.kind, on);
		},
		hold: (on) => {
			element.customization = on ? { capabilities: PREVIEW_CAPABILITIES } : null;
		},
		/** Shows the location of a saved search match or a proposed change. */
		reveal(change) {
			if (change.type === 'paragraph') element.reveal({ paragraphId: change.paragraphId });
			if (change.type === 'sheet') element.setActiveSheet(change.sheetIndex);
			if (change.type === 'cells') {
				element.setActiveSheet(change.sheetIndex);
				element.select(change.cells.map((c) => c.address).join(','));
			}
			if (change.type === 'shape_text') {
				const pages = element.controller.state.document?.pages ?? [];
				const index = pages.findIndex((p) => p.id === change.pageId);
				if (index >= 0) element.pageIndex = index;
				element.selectShapes([{ id: change.shapeId, name: '', pageId: change.pageId }]);
			}
		},
		/**
		 * Finishes what the user started before the document is read: Excel's cell edit, and the
		 * Visio edit still being written (an arrow-key nudge takes a moment), so a save asked for
		 * straight after it waits for it instead of failing.
		 */
		flush: async () => {
			if (element.commitEdit && !element.commitEdit())
				throw new Error('Finish the current cell edit.');
			if (doc.kind === 'vsdx') await settled(element.controller);
		},
		view: editorView(element, doc.kind),
		dispose: () => {
			stop?.();
			stopState?.();
			stopSettings();
			stopPerson();
			observer.disconnect();
			stopTheme();
			element.remove();
			stopAddIns?.();
		},
	};
}

/**
 * Word and Excel publish the selection's formatting and its commands as toolbar props (the same
 * object their building blocks hand a host toolbar); Visio keeps its history on the controller.
 */
function editorView(element, kind) {
	if (kind !== 'vsdx') {
		const props = () => element.getToolbarProps();
		return {
			undo: () => props().onUndo(),
			redo: () => props().onRedo(),
			state: () => {
				const format = props();
				return { canUndo: format.canUndo, canRedo: format.canRedo, format };
			},
		};
	}
	return {
		undo: () => element.undo(),
		redo: () => element.redo(),
		go: (index) => {
			element.pageIndex = index;
		},
		state: () => {
			const { edit, pageIndex, document: drawing } = element.controller.state;
			return {
				canUndo: edit.canUndo,
				canRedo: edit.canRedo,
				position: { unit: 'Page', index: pageIndex, count: drawing?.pages.length ?? 0 },
			};
		},
	};
}

/** A new empty file, made with the format's own area, which its editor loads anyway. */
export async function blankDocument(kind, templateId = 'blank') {
	if (kind === 'docx') {
		const { createDocument, parseWordDesignDefaults, saveDocx, withWordDesignDefaults } =
			await import('ooxml-core/docx');
		const settings = parseWordDesignDefaults(wordDesignPreferences()?.read());
		const preset = settings?.effectName
			? await import('ooxml-core/drawingml')
					.then(({ loadThemePresets }) => loadThemePresets())
					.then(({ THEME_EFFECT_PRESETS }) =>
						THEME_EFFECT_PRESETS.find(({ name }) => name === settings.effectName),
					)
					.catch(() => undefined)
			: undefined;
		return saveDocx(withWordDesignDefaults(createDocument(), settings, preset));
	}
	if (kind === 'xlsx') {
		const { createWorkbook, saveXlsx } = await import('ooxml-core/xlsx');
		return saveXlsx(createWorkbook());
	}
	if (kind === 'pptx' && templateId !== 'blank') {
		const { backstagePresentationBytes } = await import('ooxml-ui/pptx');
		return backstagePresentationBytes(templateId);
	}
	if (kind === 'pptx') {
		const { PresentationBuilder } = await import('ooxml-core/pptx');
		const { handler, data } = await PresentationBuilder.create({ initialSlideCount: 1 });
		try {
			return await handler.save(data.slides);
		} finally {
			handler.dispose?.();
		}
	}
	if (kind === 'vsdx') return (await import('ooxml-core/visio')).createVsdx();
	throw new Error(`Cannot create a blank ${kind} file.`);
}
