// Data > Queries & Connections: the docked pane. As in Excel it has a Queries page (Power Query
// queries, listed by name and kept untouched: they run only in Microsoft Excel) and a Connections
// page, and stays open while the workbook is edited. The actions are in `dialogs/connections.ts`.
import { connectionMessage, connectionsOf, queryTargets } from 'ooxml-core/xlsx/links';
import type { DataConnection } from 'ooxml-core/xlsx';
import { dataEditBlock, displayAddress, target, type EditorContext } from 'ooxml-core/xlsx/ui';
import {
	NO_PROVIDER,
	openConnectionProperties,
	refreshConnection,
	removeConnection,
	type ConnectionTarget,
} from './dialogs/connections';
import { listBox, tabs, text } from './dialogs/fields';
import { button, ensureStyles } from './dialogs/frame';

type Page = 'queries' | 'connections';

const pageOf = (c: DataConnection): Page => (c.powerQuery ? 'queries' : 'connections');

export function createConnectionsPane(ctx: EditorContext, element: HTMLElement) {
	const doc = element.ownerDocument;
	let opener: Element | null = null;
	let refreshing = false;
	/** The outcome of the last refresh, shown with the connection it belongs to. */
	let last: { connection: number; message: string } | undefined;
	/** The state the pane was last drawn for; the editor asks for a refresh on every change. */
	let drawn: readonly unknown[] = [];
	let view: ReturnType<typeof build> | undefined;

	const current = (): { t?: ConnectionTarget; all: readonly DataConnection[] } => {
		const t = target(ctx);
		return t ? { t, all: connectionsOf(t.workbook) } : { all: [] };
	};

	function dismiss() {
		element.hidden = true;
		ctx.requestRender();
		if (opener instanceof HTMLElement && opener.isConnected) opener.focus({ preventScroll: true });
		else ctx.grid()?.focus();
		opener = null;
	}
	element.addEventListener('keydown', (event) => {
		if (event.key !== 'Escape' || event.defaultPrevented) return;
		event.preventDefault();
		event.stopPropagation();
		dismiss();
	});

	/** The pane's controls in the current language. */
	function build() {
		ensureStyles(ctx);
		const heading = doc.createElement('h2');
		heading.textContent = ctx.t('Queries & Connections');
		element.setAttribute('aria-label', heading.textContent);
		const close = doc.createElement('button');
		close.type = 'button';
		close.className = 'xve-icon-button';
		close.textContent = '\u00d7';
		close.setAttribute('aria-label', ctx.t('Close'));
		close.addEventListener('click', dismiss);
		const header = doc.createElement('header');
		header.append(heading, close);

		const lists = {
			queries: listBox(ctx, 'Queries', sync),
			connections: listBox(ctx, 'Connections', sync),
		};
		const pages = tabs(ctx, [
			{ id: 'queries', label: 'Queries', panel: wrap(lists.queries.element) },
			{ id: 'connections', label: 'Connections', panel: wrap(lists.connections.element) },
		]);
		const details = text(ctx, '');
		details.setAttribute('role', 'status');
		const props = button(ctx, 'Properties...');
		const refresh = button(ctx, 'Refresh');
		const del = button(ctx, 'Delete');
		const actions = doc.createElement('div');
		actions.className = 'xve-connections-actions';
		actions.append(props, refresh, del);
		const note = text(
			ctx,
			'Power Query (M) queries are kept in the file but run only in Microsoft Excel. Refreshing needs data from the host.',
		);
		element.replaceChildren(header, pages.element, details, actions, note);
		pages.element.addEventListener('click', sync);

		/** Runs an action on the chosen connection of the workbook that is open now. */
		const withChosen = (run: (t: ConnectionTarget, c: DataConnection) => void) => () => {
			const { t } = current();
			const c = chosen();
			if (t && c) run(t, c);
		};
		props.addEventListener(
			'click',
			withChosen((t, c) => void openConnectionProperties(ctx, t, c)),
		);
		del.addEventListener(
			'click',
			withChosen((t, c) => void removeConnection(ctx, t, c)),
		);
		refresh.addEventListener(
			'click',
			withChosen((t, c) => {
				refreshing = true;
				sync();
				void refreshConnection(ctx, t, c)
					.then((result) => {
						last = { connection: c.id, message: result.message };
						ctx.toast(result.message, result.ok ? 'info' : 'warning');
					})
					.finally(() => {
						refreshing = false;
						sync();
					});
			}),
		);
		return { lists, pages, details, props, refresh, del, close };
	}
	function wrap(child: HTMLElement): HTMLElement {
		const panel = doc.createElement('div');
		panel.append(child);
		return panel;
	}

	function chosen(): DataConnection | undefined {
		if (!view) return undefined;
		const page = view.pages.current() as Page;
		const id = Number(view.lists[page].value());
		return current().all.find((c) => c.id === id && pageOf(c) === page);
	}

	/** The details and buttons of the chosen connection. */
	function sync(): void {
		if (!view) return;
		const { details, props, refresh, del, pages } = view;
		const { t } = current();
		const c = chosen();
		const blocked = dataEditBlock(ctx);
		const reason = blocked ? ctx.t(blocked) : '';
		props.disabled = !c || !!blocked;
		props.title = reason;
		del.disabled = !c || !!blocked || !!c.usedElsewhere;
		del.title = reason || (c?.usedElsewhere ? ctx.t(connectionMessage('in-use')) : '');
		if (!t || !c) {
			refresh.disabled = true;
			refresh.title = reason;
			details.textContent = ctx.t(
				pages.current() === 'queries'
					? 'This workbook has no queries.'
					: 'This workbook has no data connections.',
			);
			return;
		}
		const targets = queryTargets(t.workbook, c.id);
		const unusable =
			blocked ??
			(!ctx.dataSources?.()?.connections
				? NO_PROVIDER
				: targets.some((query) => query.disabled)
					? 'This query table cannot be refreshed.'
					: targets.length
						? undefined
						: 'No query table uses this connection.');
		refresh.disabled = refreshing || !!unusable;
		refresh.title = unusable ? ctx.t(unusable) : '';
		details.textContent = [
			`${ctx.t('Type')}: ${ctx.t(c.powerQuery ? 'Power Query' : c.kind)}`,
			c.queryName ? `${ctx.t('Query')}: ${c.queryName}` : '',
			c.source ? `${ctx.t('Source')}: ${displayAddress(c.source)}` : '',
			c.queryTables.length ? `${ctx.t('Loaded to')}: ${c.queryTables.join(', ')}` : '',
			c.description ?? '',
			last?.connection === c.id ? last.message : '',
		]
			.filter(Boolean)
			.join('. ');
	}

	function render(): void {
		if (element.hidden) return;
		const { t, all } = current();
		const next = [
			ctx.locale(),
			t?.workbook,
			t?.workbook.sheets.length,
			dataEditBlock(ctx),
			ctx.dataSources?.()?.connections,
			...all,
		];
		if (view && next.length === drawn.length && next.every((value, i) => value === drawn[i]))
			return;
		if (t?.workbook !== drawn[1]) last = undefined;
		const page = view?.pages.current();
		if (!view || next[0] !== drawn[0]) view = build();
		drawn = next;
		for (const [name, list] of Object.entries(view.lists)) {
			const items = all.filter((c) => pageOf(c) === name);
			const keep = list.value();
			list.setItems(items.map((c) => [String(c.id), c.name] as const));
			const pick = items.find((c) => String(c.id) === keep) ?? items[0];
			if (pick) list.select(String(pick.id));
		}
		// The first drawing shows the page that has something on it.
		view.pages.show(
			page ?? (all.length && all.every((c) => c.powerQuery) ? 'queries' : 'connections'),
		);
		sync();
	}

	return {
		refresh: render,
		toggle(trigger: Element | null) {
			if (!element.hidden) return dismiss();
			opener = trigger;
			element.hidden = false;
			render();
			if (view) view.lists[view.pages.current() as Page].element.focus();
			ctx.requestRender();
		},
	};
}
