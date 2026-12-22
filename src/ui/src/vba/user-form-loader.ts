/**
 * Loads the element of a running form (`office-ui-vba-user-form`) and defines it. It is a chunk of
 * its own, since most projects have no form. Rejects when the chunk cannot be loaded; does nothing
 * without a DOM. Later calls for the same registry are free.
 */
export async function loadVbaUserForm(registry?: CustomElementRegistry): Promise<void> {
	(await import('./user-form')).defineVbaUserForm(registry);
}
