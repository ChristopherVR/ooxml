/**
 * Registers `<office-ui-cloud-dialog>`, the frame of the storage dialogs. It loads on demand, so
 * the entries of the products do not carry it.
 */
export const defineOfficeCloudDialog = async (): Promise<void> =>
	(await import('./cloud-dialog')).defineCloudDialog();
