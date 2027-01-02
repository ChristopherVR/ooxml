<script lang="ts">
	import PenTool from '@lucide/svelte/icons/pen-tool';
	import { activateModalFocus, answerInkQuestion } from 'ooxml-ui/pptx';
	import type { InkQuestionExit } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import DialogFooter from './DialogFooter.svelte';

	const {
		annotationCount,
		slideCount,
		onkeep,
		ondiscard,
	}: { annotationCount: number; slideCount: number; onkeep: () => void; ondiscard: () => void } =
		$props();
	const t = useTranslator();

	// A press outside the dialog answers nothing.
	function leave(exit: InkQuestionExit): void {
		const answer = answerInkQuestion(exit);
		if (answer === 'keep') {
			onkeep();
		} else if (answer === 'discard') {
			ondiscard();
		}
	}
	function modalFocus(node: HTMLElement): { destroy(): void } {
		const release = activateModalFocus(node, {
			initialFocus: node,
			onEscape: () => leave('escape'),
		});
		return { destroy: release };
	}
</script>

<div class="backdrop">
	<!-- svelte-ignore a11y_no_noninteractive_element_to_interactive_role -->
	<section
		use:modalFocus
		role="alertdialog"
		tabindex="-1"
		aria-modal="true"
		aria-labelledby="keep-title"
	>
		<header>
			<b><PenTool size={20} aria-hidden="true" /></b>
			<div>
				<h2 id="keep-title">{t('pptx.presentation.keepAnnotationsTitle')}</h2>
				<p>
					{t('pptx.presentation.keepAnnotationsDescription', {
						count: annotationCount,
						slides: slideCount,
					})}
				</p>
			</div>
		</header>
		<footer>
			<DialogFooter
				actions={[
					{ id: 'discard', label: t('pptx.presentation.discardAnnotations'), icon: 'trash' },
					{
						id: 'keep',
						label: t('pptx.presentation.keepAnnotations'),
						variant: 'primary',
						icon: 'pen',
					},
				]}
				onaction={(id) => leave(id === 'keep' ? 'keep' : 'discard')}
			/>
		</footer>
	</section>
</div>

<style>
	.backdrop {
		position: fixed;
		inset: 0;
		z-index: 1250;
		display: grid;
		place-items: center;
		background: #0009;
	}
	section {
		width: min(420px, calc(100vw - 32px));
		padding: 22px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: 12px;
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
		box-shadow: 0 24px 80px #0009;
	}
	header {
		display: flex;
		gap: 12px;
	}
	header > b {
		display: grid;
		width: 40px;
		height: 40px;
		place-items: center;
		border-radius: 50%;
		background: color-mix(
			in srgb,
			var(--pptx-primary, var(--office-accent, #2563eb)) 18%,
			transparent
		);
		color: var(--pptx-primary, var(--office-accent, #2563eb));
	}
	h2,
	p {
		margin: 0;
	}
	h2 {
		font-size: 16px;
	}
	p {
		margin-top: 4px;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 13px;
	}
	footer {
		margin-top: 24px;
	}
</style>
