<script lang="ts">
	/**
	 * TextRunContent: a run's text content, honouring shared's per-script font
	 * split (`run.scriptRuns`), measured tab-stop layout (`run.tabLines`) and
	 * `u="words"` per-word underline pieces (`run.underlineWordPieces`, a ruby
	 * run; `piece.words`, a tab piece) when any is present. A small-caps tab piece (or word)
	 * nests its `caps` pieces in place of its text.
	 *
	 * The descriptors come from `pptx-viewer-shared`'s `buildParagraphs` (the
	 * per-script split was React-only before this component existed: CJK,
	 * Arabic, Hebrew and Thai text rendered in the wrong typeface here; the tab
	 * layout was likewise React-only, so a TOC-style row lost its leader dots
	 * and right-aligned page number). Used inside `TextRun`'s span / anchor /
	 * ruby base text, so all three carry the same content logic. A run shared
	 * `highlightFindMatches` marked as (part of) a Find match sits inside a
	 * `<mark data-pptx-find-match>`.
	 */
	import type { ParagraphRun } from 'ooxml-ui/pptx';
	import { findMatchMarkStyle } from 'ooxml-ui/pptx';

	import { styleToString } from '../style';

	const { run }: { run: ParagraphRun } = $props();
	const pieces = $derived(run.scriptRuns ?? run.underlineWordPieces);
</script>

{#snippet caps(parts: NonNullable<ParagraphRun['scriptRuns']>)}
	{#each parts as part, ci (ci)}
		<span style={styleToString(part.style ?? {})}>{part.text}</span>
	{/each}
{/snippet}
{#snippet content()}
	{#if run.tabLines}
		{#each run.tabLines as line, li (li)}
			<span style="display: inline-block; white-space: nowrap">
				{#each line.pieces as piece, pi (pi)}
					{#if piece.leaderStyle}
						<span aria-hidden="true" style={styleToString(piece.leaderStyle)}>
							{piece.leaderText}
						</span>
					{/if}{#if piece.words}
						{#each piece.words as word, wi (wi)}
							<span style={styleToString(word.style)}>
								{#if word.caps}{@render caps(word.caps)}{:else}{word.text}{/if}
							</span>
						{/each}
					{:else}
						<span style={styleToString(piece.style)}>
							{#if piece.caps}{@render caps(piece.caps)}{:else}{piece.text}{/if}
						</span>
					{/if}
				{/each}
			</span>{#if li < run.tabLines.length - 1}<br />{/if}
		{/each}
	{:else if pieces}
		{#each pieces as piece, i (i)}
			{#if piece.style}
				<span style={styleToString(piece.style)}>{piece.text}</span>
			{:else}
				{piece.text}
			{/if}
		{/each}
	{:else}
		{run.text}
	{/if}
{/snippet}
{#if run.findMatch}
	<mark
		data-pptx-find-match={run.findMatch}
		style={styleToString(findMatchMarkStyle(run.findMatch))}
	>
		{@render content()}
	</mark>
{:else}
	{@render content()}
{/if}
