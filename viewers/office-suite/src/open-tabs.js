/**
 * The document tabs: the open sessions, and the documents of the last visit whose editor loads
 * only when their tab is chosen ("parked"). The order is kept here, since a parked tab has no
 * session.
 *
 * What is open is remembered in two places. This window's own tabs are in session storage, so a
 * reload brings back exactly these. The profile's last tabs are in local storage, one entry for
 * the suite and one for each standalone app; one window at a time owns that entry (a Web Lock),
 * and only the owner reads and writes it. Another window starts on Home, and takes over once the
 * owner has closed.
 */
const LIMIT = 50;
const VIEWS = ['home', 'editor', 'chat', 'teams'];
const validId = (id) => typeof id === 'string' && /^[\w-]{1,100}$/u.test(id);

/** A remembered state with only what is well formed: `{ ids, active, view, chat, teams, opening }`. */
export function parseTabs(raw) {
	let value;
	try {
		value = JSON.parse(raw);
	} catch {}
	if (!value || typeof value !== 'object' || !Array.isArray(value.ids)) return null;
	const ids = [...new Set(value.ids.filter(validId))].slice(0, LIMIT);
	const active = ids.includes(value.active) ? value.active : null;
	const view = VIEWS.includes(value.view) ? value.view : 'home';
	return {
		ids,
		active,
		view: view === 'editor' && !active ? 'home' : view,
		chat: value.chat === true,
		teams: value.teams === true,
		opening: validId(value.opening) ? value.opening : null,
	};
}

export class OpenTabs {
	parked = new Map();
	#order = [];
	constructor(sessions) {
		this.sessions = sessions;
	}
	/** The ids of all document tabs, in the order of the strip. */
	get ids() {
		const open = this.sessions.sessions;
		for (const id of open.keys()) this.parked.delete(id);
		this.#order = this.#order.filter((id) => open.has(id) || this.parked.has(id));
		for (const id of [...open.keys(), ...this.parked.keys()])
			if (!this.#order.includes(id)) this.#order.push(id);
		return [...this.#order];
	}
	doc(id) {
		return this.sessions.sessions.get(id)?.doc ?? this.parked.get(id);
	}
	/** Adds tabs without opening their documents, in the order of `ids`. */
	park(docs, ids = docs.map((doc) => doc.id)) {
		for (const doc of docs) if (!this.sessions.sessions.has(doc.id)) this.parked.set(doc.id, doc);
		const rest = this.ids.filter((id) => !ids.includes(id));
		this.#order = [...ids, ...rest];
	}
	/** Follows the library: a removed document loses its parked tab, a renamed one its old name. */
	sync(files) {
		for (const id of [...this.parked.keys()]) {
			const file = files.find((entry) => entry.id === id);
			if (file) this.parked.set(id, file);
			else this.parked.delete(id);
		}
	}
	/** Moves a tab to `index` among the document tabs. */
	move(id, index) {
		if (!this.doc(id)) return;
		this.#order = this.ids.filter((key) => key !== id);
		this.#order.splice(Math.max(0, index), 0, id);
		this.sessions.update();
	}
	close(id) {
		this.parked.delete(id);
		this.sessions.close(id);
	}
}

/** Milliseconds a start waits for another window to let go of the last tabs. */
const PATIENCE = 300;

/**
 * Remembers the tabs and gives back those of the last visit.
 * @param {object} options `key` names the entry (profile and app); `local()` and `session()` return
 * the browser's stores, which can throw; `locks` is its lock manager; `enabled()` is the user's
 * setting
 */
export class TabMemory {
	#isOwner = false;
	#turn;
	#release;
	#isReady = false;
	#written = '';
	#opening = null;
	constructor({ key, local, session, locks, enabled }) {
		Object.assign(this, { key, local, session, locks, enabled });
		globalThis.addEventListener?.('pagehide', () => this.leave());
		globalThis.addEventListener?.('pageshow', (event) => event.persisted && void this.#own(0));
	}
	/**
	 * Takes the profile's entry once no other window has it, and holds it until this one goes away.
	 * Resolves with whether it could, after `patience` at most: a window that is just closing takes
	 * a moment to let go.
	 */
	#own(patience) {
		if (!this.locks) return false;
		this.#turn ??= new Promise((resolve) => {
			this.locks
				.request(this.key, {}, () => {
					this.#isOwner = true;
					resolve(true);
					return new Promise((release) => (this.#release = release));
				})
				.catch(() => resolve(false));
		});
		const late = new Promise((resolve) => setTimeout(() => resolve(this.#isOwner), patience));
		return Promise.race([this.#turn, late]);
	}
	#read(storage) {
		try {
			return parseTabs(storage().getItem(this.key));
		} catch {
			return null;
		}
	}
	#store(storage, text) {
		try {
			if (text) storage().setItem(this.key, text);
			else storage().removeItem(this.key);
		} catch {
			// A blocked or full store: the next visit starts on Home.
		}
	}
	/**
	 * What to bring back: this window's own tabs after a reload, else the profile's last ones when
	 * no other window has them. `isReload` tells the two apart; `opening` names a document that the
	 * last start began to open and never finished.
	 */
	async last() {
		if (!this.enabled()) return null;
		const own = this.#read(this.session);
		// Without Web Locks two windows could overwrite each other's tabs: each keeps only its own.
		const hasTabs = !own && this.#read(this.local);
		const owns = await this.#own(hasTabs ? PATIENCE : 0);
		const state = own ?? (owns ? this.#read(this.local) : null);
		if (state) this.#state = state;
		return state && { ...state, isReload: Boolean(own) };
	}
	/** The page goes away: a start that got this far did not crash, and another window may follow. */
	leave() {
		this.opened();
		this.#isOwner = false;
		this.#turn = undefined;
		this.#release?.();
	}
	/** From here on `save` writes. Until then a half-started app would replace what it brings back. */
	start() {
		this.#isReady = true;
	}
	/** Marks the document that this start opens by itself, until `opened()`. Written at once. */
	opening(id) {
		this.#opening = id;
		this.#write({ ...this.#state, opening: id });
	}
	opened() {
		if (!this.#opening) return;
		this.#opening = null;
		this.#write({ ...this.#state, opening: null });
	}
	#state = { ids: [], active: null, view: 'home', chat: false, teams: false };
	save(state) {
		if (!this.#isReady) return;
		this.#state = state;
		this.#write({ ...state, opening: this.#opening });
	}
	#write(state) {
		const text = this.enabled() ? JSON.stringify(state) : '';
		if (text === this.#written) return;
		this.#written = text;
		this.#store(this.session, text);
		if (this.#isOwner) this.#store(this.local, text);
	}
	/** The setting changed: forget what is stored, or start remembering. */
	reset() {
		this.#written = null;
		if (this.enabled()) {
			void this.#own(0);
		} else this.#store(this.local, '');
		this.save(this.#state);
	}
}
