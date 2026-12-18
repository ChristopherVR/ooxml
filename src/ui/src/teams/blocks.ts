// `ooxml-ui/teams/blocks`: the standalone pieces of <teams-app> mounted on their own. Apart from
// `ooxml-ui/teams`, so an app that only mounts <teams-app> does not load them.
export {
	TEAMS_BLOCKS,
	createTeamsBlocks,
	renderTeamsBlock,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
} from './app/blocks';
