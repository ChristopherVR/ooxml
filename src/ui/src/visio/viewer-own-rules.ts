import type { VisioDocument, VisioRuleResult } from 'ooxml-core/visio';
import { editErrorMessage, isEditCancellation, mergeVisioRuleResults } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController } from './controller';
import type { Translate } from './issues-text';
import { failedRules, renderUncheckedRules } from './unchecked-rules';

/** `stale`: another drawing is open, or the results were dropped. An error: nothing was checked. */
export type OwnRulesOutcome = 'checked' | 'changed' | 'stale' | Error;

type Rule = { ruleSetId: string; ruleId: string };
const key = (rule: Rule) => `${rule.ruleSetId}/${rule.ruleId}`;

/** The last check of the rule sets the drawing itself carries, and where its issues are kept. */
export class OwnRules {
	#results: readonly VisioRuleResult[] | undefined;
	#ran = new Set<string>();
	/** The drawing with the issues found, when they could not be saved in it. */
	#listed: { document: VisioDocument; shown: VisioDocument } | undefined;
	#check: object | undefined;
	constructor(private readonly controller: ViewerController) {}
	get running(): boolean {
		return this.#check !== undefined;
	}
	/** True while the issues shown are not in the file. */
	get listedOnly(): boolean {
		return this.#listed !== undefined;
	}
	/** How many rules the last check could not check. */
	get unchecked(): number {
		return this.#results?.filter((rule) => rule.status === 'not-checked').length ?? 0;
	}
	has(document: VisioDocument): boolean {
		return !!document.validation?.ruleSets?.some(
			(set) => set.enabled !== false && set.rules.length,
		);
	}
	/** Whether the last check ran a rule, or left it alone because it is ignored. */
	ran(rule: Rule | undefined): boolean {
		return !!rule && this.#ran.has(key(rule));
	}
	reset(): void {
		this.#results = undefined;
		this.#ran.clear();
		this.#listed = undefined;
		this.#check = undefined;
	}
	/** The drawing whose issues the window lists. */
	listed(document: VisioDocument): VisioDocument {
		if (this.#listed && this.#listed.document !== document) this.#listed = undefined;
		return this.#listed?.shown ?? document;
	}
	async check(): Promise<OwnRulesOutcome> {
		const { controller } = this;
		const { document } = controller.state;
		const check = (this.#check = {});
		const current = () => check === this.#check && !controller.destroyed;
		try {
			const { bytes } = controller.exportVsdx();
			const { checkDrawingRules } = await import('./diagram-rules');
			const results = await checkDrawingRules(bytes);
			if (!current()) return 'stale';
			if (!document || controller.state.document !== document) return 'changed';
			const saved = await this.#keep(document, results);
			if (!current()) return 'stale';
			if (!saved) return 'changed';
			this.#results = results;
			this.#ran = new Set(results.filter((rule) => rule.status !== 'not-checked').map(key));
			return 'checked';
		} catch (error) {
			if (!current()) return 'stale';
			const failure = error instanceof Error ? error : new Error(String(error));
			// No rule was checked, and the window names each with the reason.
			this.#results = failedRules(controller.state.document?.validation, editErrorMessage(failure));
			this.#ran.clear();
			return failure;
		} finally {
			if (check === this.#check) this.#check = undefined;
		}
	}
	/** Saves what a check found in an editable drawing, else lists it. False: the drawing changed. */
	async #keep(document: VisioDocument, results: readonly VisioRuleResult[]): Promise<boolean> {
		const { controller } = this;
		const rules = results
			.filter((rule) => rule.status === 'checked')
			.map(({ ruleSetId, ruleId, issues }) => ({ ruleSetId, ruleId, issues }));
		this.#listed = undefined;
		const { state } = controller;
		if (canEditDiagram(state) && !state.edit.busy && !state.loading)
			try {
				// LastValidated, as Visio writes it, only when no rule was left out.
				const complete = results.every((rule) => rule.status !== 'not-checked');
				await controller.applyEdits([
					{
						type: 'record-validation',
						rules,
						...(complete ? { validated: new Date().toISOString().slice(0, 19) } : {}),
					},
				]);
				return true;
			} catch (error) {
				if (isEditCancellation(error) || controller.state.document !== document) return false;
			}
		const validation = document.validation ?? {};
		const issues = [...mergeVisioRuleResults(validation, rules)];
		this.#listed = { document, shown: { ...document, validation: { ...validation, issues } } };
		return true;
	}
	renderUnchecked(host: HTMLDetailsElement, t: Translate): void {
		const results = this.#results;
		if (!results) {
			host.hidden = true;
			return;
		}
		renderUncheckedRules(host, this.controller.state.document?.validation, results, t);
	}
}
