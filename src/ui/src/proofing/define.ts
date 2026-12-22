/** Registers `<office-ui-proofing-dialog>`, which loads apart from the other elements. */
export async function defineOfficeProofingDialog(
	registry = globalThis.customElements,
): Promise<void> {
	if (!registry) return;
	const { defineProofingDialog } = await import('./proofing-dialog');
	defineProofingDialog(registry);
}
