import { fail } from './package-common';

/**
 * Where a stencil master comes from: the bytes of an opened stencil file (.vssx, .vstx or a
 * drawing), or `'org-chart'` for the Belt masters of Visio's Organization Chart stencil, which
 * this package ships and loads with the first edit that names them.
 */
export type VisioStencilSource = Uint8Array | 'org-chart';

/** Copy and validate the stencil of an edit. */
export function snapshotStencilSource(stencil: unknown): VisioStencilSource {
	if (stencil === 'org-chart') return stencil;
	if (!(stencil instanceof Uint8Array) || !stencil.length)
		fail('INVALID_EDIT', 'The stencil must be package bytes.');
	return stencil.slice();
}
