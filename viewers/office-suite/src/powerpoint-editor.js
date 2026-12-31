import { onTheme } from './themes.js';
import { editorColors, applyOfficeTheme } from './theme-tokens.js';
import { currentProfile } from './profile-state.js';
import { cloudReadOnly } from './cloud-files.js';
import { download } from './ui.js';
import { previewRefusal, reportSuiteError } from './errors.js';
import { googleFontsOption } from './font-downloads.js';
import {
	editorLocale,
	editorRadius,
	externalContentOption,
	onSettings,
	ribbonShown,
	settings,
	updateSettings,
} from './settings.js';
import {
	commentReadState,
	pptxMessages,
	presentationLoads,
	hasUntrustedVbaProject,
} from './powerpoint-parts.js';

/** Loaded with the presentation viewer. The other three editors never need its adapter. */
export async function mountPresentation({
	host,
	doc,
	changed,
	command,
	moved,
	recovery,
	editable,
	author,
	mountAddInPreferences,
	previewCapabilities,
	createPptxViewer,
	presentationSavedFormat,
}) {
	let accessReadOnly = cloudReadOnly(doc);
	// True while the deck shows the assistant's suggestions (`hold`).
	let held = false;
	let copyOnly = false;
	const loads = presentationLoads({
		editable: () => editable(editor),
		// Before any export can remove an undeclared project from the working package.
		loaded: () => (copyOnly = mustKeepSource()),
		report: (error) =>
			host.isConnected &&
			reportSuiteError(error, 'This PowerPoint action did not finish. Try again.', {
				// The active viewer already announces failed saves via its own notice.
				announce: host.hidden,
			}),
	});
	const googleFonts = googleFontsOption();
	const prefs = settings();
	const locale = editorLocale(prefs);
	// Held by reference by the viewer, so a later language adds its dictionary here.
	const messages = {};
	const dictionary = await pptxMessages(locale);
	if (dictionary) messages[locale] = dictionary;
	const externalContent = externalContentOption(prefs);
	const authorFor = author(prefs);
	const stopAddIns = mountAddInPreferences(host);
	// The viewer owns one VBA session. Its serializer applies edits before encryption.
	const revisions = new WeakMap();
	const viewer = createPptxViewer(host, {
		// Settings > Fonts; unset keeps the viewer's own Trust Center choice.
		...(googleFonts === undefined ? {} : { googleFonts }),
		...(externalContent === undefined ? {} : { allowExternalContent: externalContent }),
		...(locale ? { locale, defaultLocale: locale } : {}),
		messages,
		...(authorFor ? { authorName: authorFor } : {}),
		customization: {
			comments: { readState: { provider: commentReadState(currentProfile().id) } },
			slideChanges: { provider: commentReadState(currentProfile().id) },
		},
		showToolbar: ribbonShown(prefs),
		ribbonDisplay: prefs.ribbonDisplay,
		showThumbnails: prefs.showThumbnails,
		rulerUnit: prefs.measurementUnit,
		fileName: doc.name,
		editable: !accessReadOnly,
		// The suite owns cloud/Teams sharing; the viewer's separate collaboration invite is not cloud sync.
		hiddenActions: ['share'],
		onOpenFile: () => command('open'),
		// A new presentation is a file of its own in another tab, as in the other editors. The
		// suite has already reported a failure.
		onNewFile: (templateId) => void command('new', { templateId }).catch(() => {}),
		storage: {
			...(recovery?.live ? { live: recovery.live, label: recovery.label } : {}),
			async save(bytes, meta) {
				if (meta.isAutomatic) return recovery.saveLive(bytes, meta);
				if (meta.reason !== 'saveAs') return command('save');
				if (held) throw previewRefusal(doc.name);
				download({ bytes, name: meta.fileName });
				return { keepOriginal: true };
			},
		},
		onChange: changed,
		onSlideChange: () => moved(),
		onLiveStatus: (status) => recovery?.liveStatus?.(status, !viewer.isDirty()),
		// The suite remembers PowerPoint's Ribbon Display Options for every deck. Full-screen
		// mode is the exception: in the suite that is Simple view, which has the command bar.
		onRibbonDisplayChange: (mode) => {
			if (mode === 'fullScreen') {
				viewer.setRibbonDisplay(settings().ribbonDisplay);
				updateSettings({ layout: 'simple' });
			} else updateSettings({ ribbonDisplay: mode });
		},
		autosave: false,
		...loads.callbacks,
		availableThemes: [
			{ key: 'default', labelKey: 'pptx.settings.theme.default', theme: undefined },
		],
		onThemeChange: () => {},
	});
	const mustKeepSource = () => {
		const handler = viewer.getHandler();
		const descriptor = handler?.getVbaDescriptor();
		return (
			!!handler?.requiresPresentationCopy?.() ||
			!!descriptor?.suspicious ||
			hasUntrustedVbaProject(descriptor)
		);
	};
	const stopTheme = onTheme((theme) => {
		applyOfficeTheme(host, theme);
		viewer.setTheme({ colors: editorColors(theme), radius: editorRadius() });
	});
	// The ribbon and the display language change live; the other options apply to decks opened
	// next. Hiding the ribbon rebuilds the chrome only, so edits and the undo history stay.
	const stopSettings = onSettings((next, keys) => {
		if (keys.includes('layout') || keys.includes('showRibbon'))
			viewer.setShowToolbar(ribbonShown(next));
		if (keys.includes('ribbonDisplay')) viewer.setRibbonDisplay(next.ribbonDisplay);
		if (!keys.includes('locale')) return;
		const code = editorLocale(next) ?? 'en';
		void pptxMessages(code).then((found) => {
			if (found) messages[code] = found;
			viewer.setLocale(code);
		});
	});
	const copies = new WeakSet();
	let disposed = false;
	const editor = {
		/** The load failed after edits: the slides that came stay open and are never saved. */
		incomplete: loads.incomplete,
		async save({ copy = false } = {}) {
			const { content, revision, keepOriginal } = await viewer.getSaveSnapshot();
			if (keepOriginal && !copy)
				throw new Error('This presentation needs a separate copy to preserve the original file.');
			if (keepOriginal) copies.add(content);
			if (!copy) revisions.set(content, revision);
			return content;
		},
		requiresMacroCopy: (bytes) => copyOnly || copies.has(bytes),
		savedExtension: (bytes) => presentationSavedFormat(bytes, 'pptx'),
		rename: (name) => viewer.setFileName(name),
		clean(_name, bytes) {
			const revision = revisions.get(bytes);
			if (revision !== undefined) viewer.acknowledgeSave(revision);
		},
		load: async (bytes) => {
			if (!(await loads.run(() => viewer.loadFile(bytes))))
				throw new Error('The presentation could not be opened.');
		},
		/** Notes the slide in view; the returned function goes back to it after a reload. */
		keep: () => {
			const slide = viewer.getCurrentSlide();
			return () => slide < viewer.getSlideCount() && viewer.goToSlide(slide);
		},
		readOnly: (on) => viewer.setEditable(!(on || accessReadOnly)),
		setCloudReadOnly: (on) => {
			accessReadOnly = on;
			viewer.setEditable(!on);
		},
		hold: (on) => {
			held = on;
			for (const id of Object.keys(previewCapabilities))
				viewer.setCapability(id, on ? false : undefined);
		},
		/** Shows where a proposed change lands: its slide, with its shape selected. */
		reveal(change) {
			viewer.goToSlide(change.slideIndex);
			requestAnimationFrame(() => viewer.selectElements([change.elementId]));
		},
		/** The slide in view and its selected objects, for a question about them. */
		selected() {
			if (!viewer.getSlideCount()) return null;
			const elementIds = viewer.getSelectedElementIds();
			return {
				slideIndex: viewer.getCurrentSlide(),
				...(elementIds.length && { elementIds }),
			};
		},
		view: {
			undo: () => viewer.undo(),
			redo: () => viewer.redo(),
			go: (index) => viewer.goToSlide(index),
			state: () => ({
				canUndo: viewer.canUndo(),
				canRedo: viewer.canRedo(),
				position: {
					unit: 'Slide',
					index: viewer.getCurrentSlide(),
					count: viewer.getSlideCount(),
				},
			}),
		},
		dispose: () => {
			if (disposed) return;
			disposed = true;
			stopTheme();
			stopSettings();
			viewer.destroy();
			stopAddIns();
		},
	};
	if (!(await loads.run(() => viewer.loadFile(doc.bytes))) && !loads.incomplete()) {
		editor.dispose();
		throw new Error('The presentation could not be opened.');
	}
	return editor;
}
