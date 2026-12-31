import {
	onOfficeProfile,
	readOfficeProfile,
	sanitizeOfficeProfile,
	writeOfficeProfile,
} from '../controls-chrome';
import type {
	OfficeOptionCategory,
	OfficeOptionValues,
	OfficeOptionsChangeEvent,
	OfficeProfile,
	OfficeProfileChangeEvent,
} from '../controls';
import {
	DEFAULT_BEHAVIOUR,
	behaviourChanged,
	mergeBehaviour,
	readBehaviour,
	writeBehaviour,
	type VisioBehaviour,
} from './viewer-behaviour';
import { VISIO_OPTION_CATEGORIES, visioOptionCategories } from './viewer-options-categories';
import { openVisioAddIns } from './add-ins';
import { FONT_DOWNLOADS_KEY } from './viewer-options-trust';
import type { VisioLocale } from './ribbon-locale';
import {
	ACCESSIBILITY_DEFAULTS,
	accessibilityPreferences,
	applyAccessibilityOptions,
} from '../chrome/accessibility-preferences';
import type { RibbonLayout } from '../ribbon/customize/layout';
import {
	applyRibbonLayout,
	createRibbonPane,
	hiddenTabs,
	readRibbonLayout,
	tabValues,
	writeRibbonLayout,
	type RibbonPaneHost,
} from './viewer-ribbon-layout';

export { VISIO_OPTION_CATEGORIES };
export { DEFAULT_BEHAVIOUR, readBehaviour, type VisioBehaviour };

type OptionsDialog = HTMLElement & {
	categories: readonly OfficeOptionCategory[];
	values: OfficeOptionValues;
	defaults: OfficeOptionValues | null;
	category: string;
	show(): void;
};
/** What Customize Ribbon needs besides the behaviour settings kept here. */
export type RibbonOptionsHost = Pick<RibbonPaneHost, 'ribbon' | 'locale'>;
type Account = HTMLElement & { profile: OfficeProfile };

/** The status bar's look: Visio's product colour ("Colorful") or the neutral suite bar. */
export type StatusBarTheme = 'colorful' | 'neutral';
const THEME_KEY = 'ooxml-visio-office-theme';
export const isStatusBarTheme = (value: unknown): value is StatusBarTheme =>
	value === 'colorful' || value === 'neutral';
/** The Office Theme remembered on this device, if any (storage may be unavailable). */
export function readStatusBarTheme(): StatusBarTheme | undefined {
	try {
		const stored = globalThis.localStorage?.getItem(THEME_KEY);
		return isStatusBarTheme(stored) ? stored : undefined;
	} catch {
		return undefined;
	}
}
function writeStatusBarTheme(theme: StatusBarTheme): void {
	try {
		globalThis.localStorage?.setItem(THEME_KEY, theme);
	} catch {
		// Kept for this session only.
	}
}

/** Office Theme as Options offers it: the two light looks, or the dark theme. */
export type OfficeThemeChoice = StatusBarTheme | 'dark';
const isOfficeThemeChoice = (value: unknown): value is OfficeThemeChoice =>
	value === 'dark' || isStatusBarTheme(value);

function profileValues(
	profile: OfficeProfile,
	officeTheme: OfficeThemeChoice,
	behaviour: VisioBehaviour,
	fontDownloadsLocked: boolean | undefined,
): OfficeOptionValues {
	return {
		...accessibilityPreferences(),
		...behaviour,
		// A host decision shows read-only in place of the reader's own choice.
		...(fontDownloadsLocked === undefined ? {} : { [FONT_DOWNLOADS_KEY]: fontDownloadsLocked }),
		officeTheme,
		userName: profile.displayName,
		userInitials: profile.initial ?? '',
	};
}

/** The Options dialog element. Built once and appended to the viewer's shadow root. */
export function createOptionsDialog(doc: Document): HTMLElement {
	const dialog = doc.createElement('office-ui-options-dialog') as OptionsDialog;
	dialog.setAttribute('heading', 'Visio Options');
	dialog.categories = VISIO_OPTION_CATEGORIES;
	// Reset all options: no user name or initials, and the neutral status bar.
	dialog.defaults = {
		userName: '',
		userInitials: '',
		officeTheme: 'neutral',
		...ACCESSIBILITY_DEFAULTS,
		...DEFAULT_BEHAVIOUR,
	};
	return dialog;
}

/**
 * File > Account and File > Options share one local profile. Edits in either are written to the
 * suite-wide profile store, mirrored into the other and reported through `onProfile`.
 */
export class ViewerProfile {
	#profile: OfficeProfile = readOfficeProfile();
	#behaviour: VisioBehaviour = readBehaviour();
	#locale: VisioLocale = 'en';
	#fontDownloadsLocked: boolean | undefined;
	/** The ribbon as it was when the dialog opened. */
	#beforeRibbon: { layout: RibbonLayout; hidden: string[] } | undefined;
	readonly #dialog: OptionsDialog;
	readonly #account: Account | null;
	constructor(
		private readonly root: ShadowRoot,
		private readonly onProfile: (profile: OfficeProfile) => void = () => {},
		/** Reads and applies the Office Theme on the viewer element. */
		private readonly theme: { get(): OfficeThemeChoice; set(theme: OfficeThemeChoice): void } = {
			get: () => 'neutral',
			set: () => {},
		},
		/** Applies the behaviour Options, now and after each change. */
		private readonly onBehaviour: (behaviour: VisioBehaviour) => void = () => {},
		/** The ribbon Customize Ribbon arranges; without it the page stays empty. */
		private readonly ribbon?: RibbonOptionsHost,
	) {
		this.#dialog = root.querySelector<OptionsDialog>('office-ui-options-dialog')!;
		this.#account = root.querySelector<Account>('office-ui-account');
		this.#sync();
		this.onBehaviour({ ...this.#behaviour });
	}
	get profile(): OfficeProfile {
		return { ...this.#profile };
	}
	/**
	 * The Trust Center's language and the host's font download decision (`fontDownloadLock`):
	 * `undefined` leaves the toggle to the reader, a boolean shows it read-only with that value.
	 */
	setTrust(locale: VisioLocale, fontDownloadsLocked: boolean | undefined): void {
		if (locale === this.#locale && fontDownloadsLocked === this.#fontDownloadsLocked) return;
		this.#locale = locale;
		this.#fontDownloadsLocked = fontDownloadsLocked;
		this.#setCategories();
		this.#sync();
	}
	/** Open Visio Options, on General as Visio does. */
	showOptions(category = 'general'): void {
		this.#setCategories();
		this.#dialog.values = this.#values();
		this.#dialog.category = category;
		this.#beforeRibbon = { layout: readRibbonLayout(), hidden: hiddenTabs(this.#behaviour) };
		void this.#showRibbonPane();
		this.#dialog.show();
	}
	/** Fills the Customize Ribbon page; its element loads when the dialog first opens. */
	async #showRibbonPane(): Promise<void> {
		const host = this.ribbon;
		if (!host) return;
		// The page of the last opening shows a layout that may have changed since.
		const clear = () => this.#dialog.querySelector('[slot="pane-ribbon"]')?.remove();
		clear();
		const { defineRibbonCustomizer } = await import('../ribbon/customize/customizer');
		defineRibbonCustomizer();
		const pane = createRibbonPane(this.#dialog.ownerDocument, {
			...host,
			behaviour: () => this.#behaviour,
			hideTabs: (hidden) => this.#hideTabs(hidden),
		});
		pane.slot = 'pane-ribbon';
		clear();
		this.#dialog.append(pane);
	}
	#hideTabs(hidden: readonly string[]): void {
		this.#setBehaviour(mergeBehaviour(this.#behaviour, tabValues(hidden)));
	}
	#setBehaviour(next: VisioBehaviour): void {
		if (!behaviourChanged(next, this.#behaviour)) return;
		this.#behaviour = next;
		writeBehaviour(next);
		this.onBehaviour({ ...next });
	}
	/** Customize Ribbon shows its edits at once, so Cancel puts the ribbon back. */
	#restoreRibbon(): void {
		const before = this.#beforeRibbon;
		if (!before || !this.ribbon) return;
		this.#beforeRibbon = undefined;
		writeRibbonLayout(before.layout);
		applyRibbonLayout(this.ribbon.ribbon);
		this.#hideTabs(before.hidden);
	}
	#setCategories(): void {
		this.#dialog.categories = visioOptionCategories(
			this.#locale,
			this.#fontDownloadsLocked,
			() => openVisioAddIns(this.root, 'myAddIns'),
			this.root.host.hasAttribute('disable-macros'),
		);
	}
	wire(): () => void {
		const Abort = this.#dialog.ownerDocument.defaultView?.AbortController ?? AbortController;
		const events = new Abort();
		const options = { signal: events.signal };
		this.#dialog.addEventListener(
			'office-options-change',
			(event) => {
				const { values, changed } = (event as OfficeOptionsChangeEvent).detail;
				applyAccessibilityOptions(values, changed);
				if (isOfficeThemeChoice(values.officeTheme) && values.officeTheme !== this.theme.get()) {
					this.theme.set(values.officeTheme);
					// The light looks are remembered here; light or dark is the host's preference.
					if (values.officeTheme !== 'dark') writeStatusBarTheme(values.officeTheme);
				}
				// A locked toggle shows the host's value; the reader's own choice stays as it was.
				const next = mergeBehaviour(
					this.#behaviour,
					this.#fontDownloadsLocked === undefined
						? values
						: { ...values, [FONT_DOWNLOADS_KEY]: this.#behaviour.allowFontDownloads },
				);
				// Customize Ribbon sets the tabs itself, after the dialog took its values.
				this.#setBehaviour(mergeBehaviour(next, tabValues(hiddenTabs(this.#behaviour))));
				const initial = String(values.userInitials ?? '').trim();
				this.#update({
					displayName: String(values.userName ?? '').trim(),
					avatarColor: this.#profile.avatarColor,
					...(initial ? { initial } : {}),
				});
			},
			options,
		);
		this.#dialog.addEventListener('office-options-cancel', () => this.#restoreRibbon(), options);
		this.#account?.addEventListener(
			'office-profile-change',
			(event) => this.#update((event as OfficeProfileChangeEvent).detail.profile),
			options,
		);
		// Another Office app, another tab or the suite changed the profile.
		const stopProfile = onOfficeProfile((profile) => this.#follow(profile));
		this.#follow(readOfficeProfile());
		return () => {
			stopProfile();
			events.abort();
		};
	}
	#follow(profile: OfficeProfile): void {
		if (JSON.stringify(profile) === JSON.stringify(this.#profile)) return;
		this.#profile = profile;
		this.#sync();
		this.onProfile(this.profile);
	}
	#update(profile: OfficeProfile): void {
		// Kept for this session even when storage is unavailable (private browsing).
		this.#profile = sanitizeOfficeProfile(profile);
		writeOfficeProfile(this.#profile);
		this.#sync();
		this.onProfile(this.profile);
	}
	#sync(): void {
		if (this.#account) this.#account.profile = this.#profile;
		this.#dialog.values = this.#values();
	}
	#values(): OfficeOptionValues {
		return profileValues(
			this.#profile,
			this.theme.get(),
			this.#behaviour,
			this.#fontDownloadsLocked,
		);
	}
}
