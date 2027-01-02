import { officeUserName, onOfficeProfile } from '../chrome/account-profile';
import type { AccessibilityFollower } from '../chrome/accessibility-host';
import { followWorkbookAccessibility } from './accessibility-follow';
import { releaseDetachedStyles } from '../detached-styles';
import { definer } from '../registry';
import { installOfficeUiThemeFor } from '../theme';
/**
 * `<xlsx-editor>`: the properties, attributes and lifecycle. Methods are in element-api.ts, state
 * in editor-core.ts and the DOM in editor-shell.ts.
 */
import type { ImageProvider, Workbook } from 'ooxml-core/xlsx';
import {
	DEFAULT_AUTHOR_NAME,
	DEFAULT_FILE_NAME,
	XLSX_EDITOR_ATTRIBUTES,
	applyAttribute,
	isXlsxEditorAttribute,
	reflectAttribute,
} from './editor-attributes';
import { watchExcelAddIns } from './add-in-mount';
import type { RibbonAddInTab } from '../ribbon/add-in-tabs';
import { editorLeft, pageEditors } from './clipboard-object';
import { closeContextMenu } from './context-menu';
import { buildShell, type Shell } from './editor-shell';
import { XlsxEditorApi } from './element-api';
import { buildSurface } from './surface-shell';
import type { CloudFileProvider } from 'ooxml-core/embedding';
import type { XlsxEditorEventMap, XlsxEditorMode } from './events';
import type { XlsxCollaborationOptions } from './collaboration-types';
import type { EditorLocale, EditorLocaleInput, ExcelCustomization } from 'ooxml-core/xlsx/ui';
import {
	applyThemeColors,
	normalizeThemeMode,
	type EditorThemeMode,
	type XlsxTheme,
} from './theme';

/** Theme tokens, applied to the host as `--xve-<kebab-key>` custom properties. */
export type XlsxThemeColors = Partial<XlsxTheme>;

type Listener<K extends keyof XlsxEditorEventMap> = (
	this: XlsxEditorElement,
	event: CustomEvent<XlsxEditorEventMap[K]>,
) => unknown;

/** Typed event overloads (redeclaring hides the inherited ones, so the DOM map is repeated). */
export interface XlsxEditorElement {
	addEventListener<K extends keyof XlsxEditorEventMap>(
		type: K,
		listener: Listener<K>,
		options?: boolean | AddEventListenerOptions,
	): void;
	addEventListener<K extends keyof HTMLElementEventMap>(
		type: K,
		listener: (this: XlsxEditorElement, event: HTMLElementEventMap[K]) => unknown,
		options?: boolean | AddEventListenerOptions,
	): void;
	addEventListener(
		type: string,
		listener: EventListenerOrEventListenerObject,
		options?: boolean | AddEventListenerOptions,
	): void;
	removeEventListener<K extends keyof XlsxEditorEventMap>(
		type: K,
		listener: Listener<K>,
		options?: boolean | EventListenerOptions,
	): void;
	removeEventListener<K extends keyof HTMLElementEventMap>(
		type: K,
		listener: (this: XlsxEditorElement, event: HTMLElementEventMap[K]) => unknown,
		options?: boolean | EventListenerOptions,
	): void;
	removeEventListener(
		type: string,
		listener: EventListenerOrEventListenerObject,
		options?: boolean | EventListenerOptions,
	): void;
}

export class XlsxEditorElement extends XlsxEditorApi {
	static get observedAttributes(): readonly string[] {
		return XLSX_EDITOR_ATTRIBUTES;
	}
	private shell: Shell | undefined;
	private disposeSurface: (() => void) | undefined;
	private addIns: readonly RibbonAddInTab[] = [];
	private stopAddIns: (() => void) | undefined;
	private stopUserName: (() => void) | undefined;
	private accessibility: AccessibilityFollower | undefined;
	private leaving: ReturnType<typeof setTimeout> | undefined;

	connectedCallback(): void {
		clearTimeout(this.leaving);
		this.leaving = undefined;
		pageEditors.add(this);
		this.core.collab.resume();
		installOfficeUiThemeFor(this);
		this.core.webfonts.connect();
		this.core.hostFonts.resume();
		this.core.live.sync();
		this.followUserName();
		this.stopUserName ??= onOfficeProfile(({ displayName }) => this.followUserName(displayName));
		if (this.surfaceOnly) {
			this.disposeSurface ??= buildSurface(this.core);
			this.accessibility ??= followWorkbookAccessibility(this.core);
			this.core.requestRender();
			return;
		}
		const firstMount = !this.shell;
		if (!this.shell) {
			this.shell = buildShell(this.core);
			this.chrome = this.shell.chrome;
			this.openShare = () => this.shell?.share.open();
			this.closeBackstage = () => this.shell?.backstage.close();
			if (this.addIns.length) this.shell.ribbon.setAddIns(this.addIns);
		}
		this.shell.ribbon.connect();
		this.accessibility ??= this.shell.followAccessibility();
		this.core.vba.mount();
		this.stopAddIns = watchExcelAddIns(this.core.ctx);
		this.recovery.connect();
		if (firstMount) this.core.requestRender();
	}

	/**
	 * Applies the attribute as it is now: a change made inside another element reaction is reported
	 * late, after newer writes, and its own value would undo them.
	 */
	attributeChangedCallback(name: string): void {
		if (isXlsxEditorAttribute(name)) applyAttribute(this, name, this.getAttribute(name));
	}
	disconnectedCallback(): void {
		this.recovery.disconnect();
		this.stopAddIns?.();
		this.stopUserName?.();
		this.stopUserName = undefined;
		this.accessibility?.detach();
		this.accessibility = undefined;
		this.core.webfonts.disconnect();
		// Host File tab pages unmount with the editor; showing one again remounts it.
		this.shell?.backstage.destroy();
		this.shell?.ribbon.disconnect();
		closeContextMenu(this.core.ctx);
		this.core.ctx.grid()?.closePopups?.();
		if (this.disposeSurface) {
			this.disposeSurface();
			this.disposeSurface = undefined;
		}
		releaseDetachedStyles(this);
		// Still away once this task ends, so not a move between parents: leave the room until it is back.
		this.leaving ??= setTimeout(() => {
			this.leaving = undefined;
			if (this.isConnected) return;
			editorLeft(this);
			this.core.vba.dispose();
			this.core.live.sync();
			this.core.collab.park();
			this.core.hostFonts.park();
		});
	}

	/** Interface language: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` (any tag mapping to one). */
	get locale(): EditorLocale {
		return this.core.locale;
	}
	set locale(value: EditorLocaleInput) {
		this.core.setLocale(value);
		reflectAttribute(this, 'locale', this.core.locale);
	}

	get readOnly(): boolean {
		return this.core.readOnly;
	}
	/** True when the workbook cannot be edited: this switch, a `viewer` role or `capabilities.edit` off. */
	set readOnly(value: boolean) {
		this.core.setReadOnly(Boolean(value));
		reflectAttribute(this, 'read-only', this.core.hostReadOnly);
	}

	/**
	 * `edit` or `view`, Excel's Editing / Viewing switch. Setting it sets the host's `readOnly`
	 * switch, so `view` always applies and `edit` stays `view` while a `viewer` role, a read-only
	 * file or `capabilities.edit` holds the workbook. Each effective change fires `mode-change`.
	 */
	get mode(): XlsxEditorMode {
		return this.readOnly ? 'view' : 'edit';
	}
	set mode(mode: XlsxEditorMode) {
		this.readOnly = mode === 'view';
	}

	/**
	 * The host customisation (`ExcelCustomization`): `capabilities`, `ribbon.hiddenTabs`,
	 * `backstage.extraPages` and `contextMenu.extraCommands`. Applied when the object identity changes, so keep it stable;
	 * `null` restores the defaults.
	 */
	get customization(): ExcelCustomization | null {
		return this.core.customizationInput;
	}
	set customization(value: ExcelCustomization | null | undefined) {
		if (!this.core.setCustomization(value ?? null)) return;
		this.shell?.ribbon.applyHiddenTabs();
		this.shell?.backstage.applyCustomization();
	}

	/**
	 * Cloud places (OneDrive, or a host's own) File > Open offers next to "This device". A workbook
	 * opened from one saves back to its file through the provider's storage until another
	 * workbook is shown. Empty (the default) keeps File > Open as it was.
	 */
	get fileProviders(): readonly CloudFileProvider[] {
		return this.core.fileProviders;
	}
	set fileProviders(value: readonly CloudFileProvider[] | null | undefined) {
		this.core.fileProviders = value ?? [];
		this.shell?.backstage.applyCustomization();
	}

	/** Host provider for IMAGE formulas. Unset by default. Changes apply on the next calculation. */
	get imageProvider(): ImageProvider | undefined {
		return this.core.imageProvider;
	}
	set imageProvider(value: ImageProvider | undefined) {
		this.core.imageProvider = value;
	}

	/** Shown in the title bar and used by Save and Download. Default `Book1.xlsx`. */
	get fileName(): string {
		return this.core.fileName;
	}
	set fileName(value: string) {
		this.core.fileName = value || DEFAULT_FILE_NAME;
		this.chrome?.fileNameChanged();
		reflectAttribute(this, 'file-name', this.core.fileName);
	}

	/** Without a name from the host, the User name of File > Options (one for every Office app). */
	private followUserName(name = officeUserName()): void {
		if (!this.hasAttribute('author-name')) this.core.authorName = name || DEFAULT_AUTHOR_NAME;
	}

	/**
	 * Author recorded on new comments. Default: the User name set in File > Options of any of the
	 * Office apps on this device, else `Author`.
	 */
	get authorName(): string {
		return this.core.authorName;
	}
	set authorName(value: string) {
		if (value) {
			this.core.authorName = value;
			reflectAttribute(this, 'author-name', value);
			return;
		}
		// No name of the host's: the user's own again.
		this.removeAttribute?.('author-name');
		this.followUserName();
	}

	/**
	 * Check data validation when Replace and Replace All (the Find and Replace dialog and the
	 * `workflows.find` operations) write a value, and leave cells it refuses unchanged. Default
	 * false: like Excel, Replace does not apply data validation. A call can override it.
	 */
	get validateReplace(): boolean {
		return this.core.validateReplace;
	}
	set validateReplace(value: boolean) {
		this.core.validateReplace = value === true;
	}

	/** `light`, `dark` or `auto` (default, inherits the Office scope and system appearance). */
	get theme(): EditorThemeMode {
		return this.core.theme;
	}
	set theme(value: EditorThemeMode) {
		const previous = this.core.theme;
		this.core.theme = normalizeThemeMode(value);
		reflectAttribute(this, 'theme', this.core.theme);
		if (this.core.theme === 'auto') {
			if (previous !== 'auto' && this.getAttribute('data-office-theme') === previous)
				this.removeAttribute('data-office-theme');
		} else this.setAttribute('data-office-theme', this.core.theme);
	}

	get showToolbar(): boolean {
		return this.core.showToolbar;
	}
	set showToolbar(value: boolean) {
		this.core.showToolbar = value !== false;
		reflectAttribute(this, 'show-toolbar', this.core.showToolbar);
		this.core.requestRender();
	}

	get showFormulaBar(): boolean {
		return this.core.showFormulaBar;
	}
	set showFormulaBar(value: boolean) {
		this.core.showFormulaBar = value !== false;
		reflectAttribute(this, 'show-formula-bar', this.core.showFormulaBar);
		this.core.requestRender();
	}

	/** Token overrides applied inline as `--xve-*` custom properties. */
	get themeColors(): XlsxThemeColors {
		return this.core.themeColors;
	}
	set themeColors(value: XlsxThemeColors | undefined) {
		this.core.themeColors = { ...(value ?? {}) };
		this.core.appliedThemeVars = applyThemeColors(
			this,
			this.core.appliedThemeVars,
			this.core.themeColors,
		);
	}

	/** Command ids the ribbon, menus, Tell me and shortcuts leave out. */
	get hiddenActions(): string[] {
		return this.core.hiddenActions;
	}
	set hiddenActions(value: readonly string[]) {
		this.core.hiddenActions = [...(value ?? [])];
		this.core.requestRender();
	}

	/**
	 * Tabs a host adds after Excel's own, as an Office add-in does. Each command runs its `run`
	 * callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the editor.
	 */
	get ribbonAddIns(): readonly RibbonAddInTab[] {
		return this.addIns;
	}
	set ribbonAddIns(value: readonly RibbonAddInTab[]) {
		this.addIns = value ?? [];
		this.shell?.ribbon.setAddIns(this.addIns);
	}

	/**
	 * The open workbook model, or null. Assigning one shows it with a fresh undo history. Reading it
	 * finishes a recalculation still under way, so its formula results are final.
	 */
	get workbook(): Workbook | null {
		this.core.session?.calculation?.finish();
		return this.core.workbook ?? null;
	}
	set workbook(value: Workbook | null) {
		this.core.loadGeneration++;
		this.core.loading = false;
		this.core.setWorkbook(value ?? undefined);
		this.chrome?.setSaveState('saved');
	}

	/** Unsaved changes since the last load, save or `markClean()`. */
	get dirty(): boolean {
		return this.core.dirty.dirty;
	}

	/**
	 * Shares the open workbook in a room while set: a workbook opened later joins the same room
	 * (the room's content wins when it already has a workbook); `null` leaves it. A window joining
	 * an existing room still needs a workbook open (`newWorkbook()` is enough).
	 */
	get collaboration(): XlsxCollaborationOptions | null {
		return this.core.collab.wanted ?? null;
	}
	set collaboration(value: XlsxCollaborationOptions | null | undefined) {
		this.core.collab.want(value ?? undefined);
	}

	get activeSheet(): number {
		return this.core.activeSheet;
	}
	set activeSheet(index: number) {
		this.setActiveSheet(index);
	}
}

declare global {
	interface HTMLElementTagNameMap {
		'xlsx-editor': XlsxEditorElement;
	}
}

/** Registers `<xlsx-editor>` once; a no-op without a DOM (server rendering). */
export const defineXlsxEditor = definer('xlsx-editor', () => XlsxEditorElement);
