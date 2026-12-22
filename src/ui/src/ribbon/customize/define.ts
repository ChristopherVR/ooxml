/** Registers `<office-ui-ribbon-customizer>`, which loads apart from the other elements. */
export async function defineOfficeRibbonCustomizer(
	registry = globalThis.customElements,
): Promise<void> {
	if (!registry) return;
	const { defineRibbonCustomizer } = await import('./customizer');
	defineRibbonCustomizer(registry);
}
