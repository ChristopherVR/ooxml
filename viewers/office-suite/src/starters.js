/** Home reads these labels without loading an editor or document engine. */
export const starters = [
	{
		id: 'project-brief',
		kind: 'docx',
		title: 'Project brief',
		description: 'Set a goal, define scope and assign milestones.',
	},
	{
		id: 'meeting-notes',
		kind: 'docx',
		title: 'Meeting notes',
		description: 'Record decisions, owners and due dates.',
	},
	{
		id: 'budget',
		kind: 'xlsx',
		title: 'Monthly budget',
		description: 'Compare planned and actual spending with live totals.',
	},
	{
		id: 'invoice',
		kind: 'xlsx',
		title: 'Invoice',
		description: 'Calculate line items, tax and the amount due.',
	},
	{
		id: 'project-update',
		kind: 'pptx',
		title: 'Project update',
		description: 'Share progress, key figures and next steps.',
	},
	{
		id: 'pitch',
		kind: 'pptx',
		title: 'Pitch deck',
		description: 'Introduce a problem, your idea and a proposal.',
	},
	{
		id: 'cross-functional-flowchart',
		kind: 'vsdx',
		title: 'Swimlane flowchart',
		description: 'Map each handoff across three teams.',
	},
	{
		id: 'organization-chart',
		kind: 'vsdx',
		title: 'Organisation chart',
		description: 'Connect six roles with editable reporting lines.',
	},
];

/** Each choice builds a fresh, editable package using the same engines as File > New. */
export async function createStarter(id) {
	const item = starters.find((entry) => entry.id === id);
	if (!item) throw new Error('Unknown starter template.');
	return (await import('./starters-build.js')).buildStarter(item);
}
