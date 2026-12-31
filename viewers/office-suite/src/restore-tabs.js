/** How long a document must stay open before the start that opened it counts as finished. */
const SETTLED = 3000;

/**
 * Brings back the tabs of the last visit when the app starts (see open-tabs.js). Only the document
 * to show is opened; the others keep a tab whose editor loads when it is chosen. An address that
 * names something to open, a launch link or a picked file goes first, and the tabs then only join
 * the strip. A start that never finished opening its document is followed by one on Home.
 */
export class TabRestore {
	last = null;
	hasFailed = false;
	/** `list()` reads the library's index. */
	constructor({ memory, tabs, list }) {
		Object.assign(this, { memory, tabs, list });
	}
	/**
	 * Reads what the last visit left. `addressed` is the document the address names; returns it, or
	 * null when reloading this window would only repeat the start that did not finish. The address
	 * follows a document once it has opened, so a page reloaded before that (`reloaded`) returns to
	 * the tab that was in front.
	 */
	async begin(addressed, reloaded = false) {
		this.last = await this.memory.last();
		const { opening, isReload, view, active } = this.last ?? {};
		if (addressed && reloaded && isReload && view === 'editor') addressed = active;
		this.hasFailed = Boolean(opening) && (!addressed || (isReload && opening === addressed));
		return this.hasFailed ? null : addressed;
	}
	/** Adds the tabs once the library is read. Documents that are gone are left out. */
	async park() {
		if (this.last?.ids.length) {
			const files = await this.list();
			const docs = this.last.ids.map((id) => files.find((file) => file.id === id)).filter(Boolean);
			this.tabs.park(docs);
		}
		this.memory.start();
	}
	/**
	 * What to show when nothing else was asked for: `{ view, id? }`, or undefined for Home. A
	 * reload is not such a start, since its address already says what was on screen.
	 */
	first() {
		if (!this.last || this.last.isReload || this.hasFailed) return undefined;
		const { view, active } = this.last;
		if (view === 'home') return undefined;
		if (view !== 'editor') return { view };
		return this.tabs.doc(active) ? { view, id: active } : undefined;
	}
	/** The document whose opening the last start did not finish, if it still has a tab. */
	failed() {
		return this.hasFailed ? this.tabs.doc(this.last.opening) : undefined;
	}
	/** Runs `open(id)` as part of this start. A reported failure has finished the start too. */
	async open(id, open) {
		this.memory.opening(id);
		try {
			await open(id);
		} catch (error) {
			this.memory.opened();
			throw error;
		}
		setTimeout(() => this.memory.opened(), SETTLED);
	}
}
