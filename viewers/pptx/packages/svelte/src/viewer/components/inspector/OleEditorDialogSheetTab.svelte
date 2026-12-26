<script lang="ts">
	/**
	 * The "sheet" content tab of `OleEditorDialog`, mirroring React's `OleSheetGridEditor`.
	 * It reports every blur: the shared controller, which `OleEditorDialog` owns, reads and writes
	 * the content and sees whether anything changed.
	 */
	import type { OleSheetGrid } from 'pptx-viewer-core';

	import { useTranslator } from '../../../i18n/context';

	const {
		grid,
		onedit,
	}: {
		grid: OleSheetGrid | undefined;
		onedit: (row: number, col: number, value: string) => void;
	} = $props();
	const t = useTranslator();
</script>

{#if !grid || grid.rows.length === 0}
	<p class="hint">{t('pptx.ole.editDialog.emptySheet')}</p>
{:else}
	<div class="grid-wrap">
		<table>
			<tbody>
				{#each grid.rows as row, rowIndex (rowIndex)}
					<tr>
						{#each row.cells as cell, colIndex (colIndex)}
							<td>
								<input
									type="text"
									value={cell.value}
									aria-label={t('pptx.ole.editDialog.cellEditLabel')}
									onblur={(event) => onedit(rowIndex, colIndex, event.currentTarget.value)}
								/>
							</td>
						{/each}
					</tr>
				{/each}
			</tbody>
		</table>
	</div>
{/if}

<style>
	.hint {
		margin: 0;
		font-size: 11px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
	}

	.grid-wrap {
		max-height: 50vh;
		overflow: auto;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
	}

	table {
		width: 100%;
		border-collapse: collapse;
		font-size: 12px;
	}

	td {
		padding: 0;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
	}

	input {
		box-sizing: border-box;
		width: 100%;
		padding: 5px 6px;
		border: none;
		background: transparent;
		color: inherit;
		font: inherit;
	}

	input:focus {
		background: var(--pptx-accent, var(--office-selected, #e5e7eb));
		outline: none;
	}
</style>
