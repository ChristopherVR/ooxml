import { readFileSync } from 'node:fs';

import { ɵresolveComponentResources as resolveComponentResources } from '@angular/core';

export function readViewerTestResource(url: string): string {
	return readFileSync(new URL(url, import.meta.url), 'utf8');
}

/** Load authored external templates before plain JIT TestBed inspects a component. */
export function resolveViewerComponentResources(): Promise<void> {
	return resolveComponentResources(async (url) => readViewerTestResource(url));
}

/**
 * Finish the lazy import a connected `pptx-ui-contextual-ribbon` starts for its controls. Nothing
 * awaits it, so a file that mounts the contextual ribbon calls this from `afterAll`: left pending,
 * the import resolves after the file's environment is torn down and fails the run with an
 * EnvironmentTeardownError.
 */
export async function settleContextualRibbonControls(): Promise<void> {
	await import('../../../../../../src/ui/src/pptx/web-components/contextual-ribbon-controls');
}
