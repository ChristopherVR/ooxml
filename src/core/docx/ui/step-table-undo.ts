// Step history can remove cells while undoing an insertion, including edits that arrived
// after it. Track peer text by paragraph id, which stays with a cell as the grid changes.
import type { Transaction } from 'prosemirror-state';

export class PeerTableText {
	private readonly paragraphs = new Set<string>();

	/** Only the authority's steps, between the rollback and replay of unconfirmed local edits. */
	received(tr: Transaction, start: number, count: number): void {
		for (let i = start; i < start + count; i++) {
			const after = tr.docs[i + 1] ?? tr.doc;
			tr.mapping.maps[i]!.forEach((_a, _b, from, to) => {
				if (from === to) return;
				after.nodesBetween(from, to, (node, _pos, parent) => {
					if (node.isTextblock && parent?.type.name === 'tableCell' && node.textContent)
						this.paragraphs.add(String(node.attrs.id));
				});
			});
		}
	}

	/** A cell must go as a whole. Undoing a local text edit inside it is safe. */
	removedBy(tr: Transaction): boolean {
		if (!this.paragraphs.size) return false;
		return tr.mapping.maps.some((map, i) => {
			let found = false;
			map.forEach((from, to) => {
				if (from === to) return;
				tr.docs[i]!.nodesBetween(from, to, (node, pos) => {
					if (node.type.name !== 'tableCell' || pos < from || pos + node.nodeSize > to) return;
					found ||= node.children.some(
						(child) => child.textContent && this.paragraphs.has(String(child.attrs.id)),
					);
					return !found;
				});
			});
			return found;
		});
	}
}
