import { html, nothing, type TemplateResult } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { definer } from '../../registry';
import { moduleGlyph, vbaGlyph } from '../icons';
import { vbaTranslator, vbaUiStrings, type VbaUiStrings } from '../strings/index';
import type { VbaEditorGroup, VbaEditorModule, VbaEditorProject } from '../types';
import css from './project-tree.css?raw';

/** The tree's events: `{ module }` (a module id). */
export const VBA_TREE_EVENTS = {
	select: 'office-vba-module-select',
	open: 'office-vba-module-open',
} as const;

const ROOT = 'project';

interface Row {
	id: string;
	parent: string | null;
	expandable: boolean;
	module?: VbaEditorModule;
}

/**
 * `<office-ui-vba-project-tree>`: the Project Explorer. The project is the root; under it a
 * folder per `project.groups` entry that has modules (the host names them: "Microsoft Excel
 * Objects", "Modules"...), then the modules. A WAI-ARIA tree with one Tab stop: Up and Down walk
 * the visible rows, Right opens a folder or enters it, Left closes it or goes to its parent, Home
 * and End jump. Moving onto a module selects it (`office-vba-module-select`); Enter or a double
 * click opens its code (`office-vba-module-open`). A locked project shows the root alone.
 */
export class OfficeUiVbaProjectTree extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		project: { attribute: false },
		selected: { type: String },
		locale: { type: String },
		strings: { attribute: false },
		collapsed: { state: true },
		focusId: { state: true },
	};
	declare project: VbaEditorProject | null;
	declare selected: string;
	declare locale: string;
	declare strings: Partial<VbaUiStrings> | null;
	declare collapsed: ReadonlySet<string>;
	declare focusId: string;

	constructor() {
		super();
		this.project = null;
		this.selected = '';
		this.locale = '';
		this.strings = null;
		this.collapsed = new Set();
		this.focusId = '';
	}

	private groups(): { group: VbaEditorGroup; modules: VbaEditorModule[] }[] {
		const project = this.project;
		if (!project || project.locked) return [];
		return project.groups
			.map((group) => ({
				group,
				modules: project.modules.filter((module) => module.kind === group.kind),
			}))
			.filter((entry) => entry.modules.length > 0);
	}

	/** The rows a keyboard walk visits, in order (children of closed rows left out). */
	private rows(): Row[] {
		if (!this.project) return [];
		const rows: Row[] = [{ id: ROOT, parent: null, expandable: !this.project.locked }];
		if (this.collapsed.has(ROOT)) return rows;
		for (const { group, modules } of this.groups()) {
			const id = `group-${group.kind}`;
			rows.push({ id, parent: ROOT, expandable: true });
			if (this.collapsed.has(id)) continue;
			for (const module of modules)
				rows.push({ id: `module-${module.id}`, parent: id, expandable: false, module });
		}
		return rows;
	}

	private toggle(id: string, open: boolean): void {
		const next = new Set(this.collapsed);
		if (open) next.delete(id);
		else next.add(id);
		this.collapsed = next;
	}

	private moveTo(row: Row | undefined): void {
		if (!row) return;
		this.focusId = row.id;
		this.renderRoot.querySelector<HTMLElement>(`[data-row="${row.id}"]`)?.focus();
		if (row.module && row.module.id !== this.selected) {
			this.selected = row.module.id;
			this.fire(VBA_TREE_EVENTS.select, { module: row.module.id });
		}
	}

	private onKey(event: KeyboardEvent): void {
		const rows = this.rows();
		const at = Math.max(
			0,
			rows.findIndex((row) => row.id === this.current(rows)),
		);
		const row = rows[at];
		if (!row) return;
		const open = row.expandable && !this.collapsed.has(row.id);
		const moves: Record<string, Row | undefined> = {
			ArrowDown: rows[at + 1],
			ArrowUp: rows[at - 1],
			Home: rows[0],
			End: rows.at(-1),
		};
		if (Object.hasOwn(moves, event.key)) this.moveTo(moves[event.key]);
		else if (event.key === 'ArrowRight') {
			if (row.expandable && !open) this.toggle(row.id, true);
			else if (open) this.moveTo(rows[at + 1]);
		} else if (event.key === 'ArrowLeft') {
			if (open) this.toggle(row.id, false);
			else this.moveTo(rows.find((item) => item.id === row.parent));
		} else if (event.key === 'Enter') {
			if (row.module) this.fire(VBA_TREE_EVENTS.open, { module: row.module.id });
			else if (row.expandable) this.toggle(row.id, !open);
		} else return;
		event.preventDefault();
	}

	/** The row that holds the Tab stop: the focused one, else the selected module, else the root. */
	private current(rows: Row[]): string {
		if (rows.some((row) => row.id === this.focusId)) return this.focusId;
		const selected = `module-${this.selected}`;
		return rows.some((row) => row.id === selected) ? selected : ROOT;
	}

	/** The rows with their level and place among their siblings (the tree is flat in the DOM). */
	private placed(rows: Row[]): { row: Row; level: number; size: number; position: number }[] {
		const siblings = new Map<string | null, Row[]>();
		for (const row of rows) siblings.set(row.parent, [...(siblings.get(row.parent) ?? []), row]);
		const level = (row: Row): number => (row.parent === null ? 1 : row.module ? 3 : 2);
		return rows.map((row) => {
			const group = siblings.get(row.parent) ?? [row];
			return { row, level: level(row), size: group.length, position: group.indexOf(row) + 1 };
		});
	}

	private label(row: Row): { text: string; icon: TemplateResult } {
		const project = this.project!;
		if (row.module) return { text: row.module.name, icon: moduleGlyph(row.module.kind) };
		if (row.id === ROOT) {
			const text = project.document ? `${project.name} (${project.document})` : project.name;
			return { text, icon: vbaGlyph('project') };
		}
		const kind = row.id.slice('group-'.length);
		const group = project.groups.find((item) => item.kind === kind);
		return { text: group?.label ?? kind, icon: vbaGlyph('folder') };
	}

	protected override render() {
		const t = vbaTranslator(vbaUiStrings(this.locale, this.strings));
		const rows = this.rows();
		const tabStop = this.current(rows);
		return html`<div role="tree" aria-label=${t('projectTree')} @keydown=${this.onKey}
			>${this.placed(rows).map(({ row, level, size, position }) => {
				const open = row.expandable && !this.collapsed.has(row.id);
				const { text, icon } = this.label(row);
				return html`<div
					role="treeitem"
					class="item row"
					data-row=${row.id}
					aria-level=${level}
					aria-setsize=${size}
					aria-posinset=${position}
					aria-expanded=${row.expandable ? String(open) : nothing}
					aria-selected=${row.module ? String(row.module.id === this.selected) : nothing}
					tabindex=${row.id === tabStop ? '0' : '-1'}
					style="padding-inline-start: calc(${level - 1} * 1.25rem + 0.25rem)"
					@focus=${() => (this.focusId = row.id)}
					@click=${() => {
						if (row.expandable && row.id !== ROOT) this.toggle(row.id, !open);
						this.moveTo(row);
					}}
					@dblclick=${() => row.module && this.fire(VBA_TREE_EVENTS.open, { module: row.module.id })}
					><span class="twisty" aria-hidden="true">${row.expandable ? (open ? '▾' : '▸') : ''}</span
					>${icon}<span class="label">${text}</span>${
						row.id === ROOT && this.project?.locked
							? html`<span class="locked">${t('lockedTitle')}</span>`
							: nothing
					}</div
				>`;
			})}</div
		>`;
	}
}

export const defineVbaProjectTree = definer(
	'office-ui-vba-project-tree',
	() => OfficeUiVbaProjectTree,
);
