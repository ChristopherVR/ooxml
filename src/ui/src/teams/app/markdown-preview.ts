import { html, nothing } from 'lit';
import { markdownBlocks, markdownInline } from 'ooxml-core/teams';
import { teamsI18n, type TeamsI18n } from '../i18n/translator';

function inline(text: string, base: string) {
	return markdownInline(text, base).map((token) => {
		if (token.kind === 'strong') return html`<strong>${token.text}</strong>`;
		if (token.kind === 'emphasis') return html`<em>${token.text}</em>`;
		if (token.kind === 'code') return html`<code>${token.text}</code>`;
		if (token.kind === 'link')
			return html`<a href=${token.url!} target="_blank" rel="noopener noreferrer"
				>${token.text}</a
			>`;
		return token.text;
	});
}

/** Render core tokens as Lit text bindings. Never insert peer-provided HTML. */
export function markdownPreview(source: string, base: string, i18n: TeamsI18n = teamsI18n()) {
	const blocks = markdownBlocks(source);
	return blocks.map((block, index) => {
		if (block.kind === 'list') {
			const ordered = block.ordinal !== undefined;
			const sameList = (i: number) =>
				blocks[i]?.kind === 'list' && (blocks[i]?.ordinal !== undefined) === ordered;
			if (sameList(index - 1)) return nothing;
			let end = index + 1;
			while (sameList(end)) end++;
			const items = blocks
				.slice(index, end)
				.map(
					(item) =>
						html`<li class=${item.checked === undefined ? '' : 'task-list'}>
							${item.checked === undefined ? nothing : html`<input type="checkbox" aria-label=${item.text} ?checked=${item.checked} disabled />`}${inline(item.text, base)}
						</li>`,
				);
			return ordered
				? html`<ol start=${block.ordinal}>
						${items}
					</ol>`
				: html`<ul>
						${items}
					</ul>`;
		}
		if (block.kind === 'code') return html`<pre><code>${block.text}</code></pre>`;
		if (block.kind === 'table' && block.table) {
			const table = block.table;
			return html`<div
				class="markdown-table"
				tabindex="0"
				role="region"
				aria-label=${i18n.t('preview.markdownTable')}
			>
				<table>
					<thead>
						<tr>
							${table.headers.map((cell, column) => html`<th scope="col" data-align=${table.align[column] ?? 'left'}>${inline(cell, base)}</th>`)}
						</tr>
					</thead>
					<tbody>
						${table.rows.map(
							(row) =>
								html`<tr>
									${row.map((cell, column) => html`<td data-align=${table.align[column] ?? 'left'}>${inline(cell, base)}</td>`)}
								</tr>`,
						)}
					</tbody>
				</table>
			</div>`;
		}
		const text = inline(block.text, base);
		if (block.kind === 'quote') return html`<blockquote>${text}</blockquote>`;
		if (block.kind === 'heading')
			return html`<div role="heading" aria-level=${block.level} class="heading">${text}</div>`;
		return html`<p>${text}</p>`;
	});
}
