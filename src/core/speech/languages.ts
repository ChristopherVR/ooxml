/**
 * The word lists of the coach, by language. They are short on purpose: only words that are nearly
 * always filler are listed, because a wrong remark is worse than a missed one ("like", "so" and
 * "well" are ordinary words more often than not). A host can add its own.
 *
 * @module speech/languages
 */
import type { PaceTarget } from './types';

export interface CoachWording {
	phrase: string;
	/** What to say instead. */
	suggestion?: string | undefined;
}

export interface CoachLanguage {
	/** Words and phrases, in lower case. */
	fillers: readonly string[];
	/**
	 * Words before which a filler phrase is ordinary speech: "what kind of car", "do you know". By
	 * phrase.
	 */
	fillersNotAfter?: Readonly<Record<string, readonly string[]>> | undefined;
	/** Everyday words that say nothing about the topic, left out of the often used ones. */
	common: readonly string[];
	/** Wording that leaves people out or may offend. */
	wording: readonly CoachWording[];
	pace: PaceTarget;
	/** Average syllables in a word, for the estimate from sound alone. */
	syllablesPerWord?: number | undefined;
}

/**
 * Words per minute. PowerPoint's documentation recommends this range for presenting; it is used for
 * the other languages too until there is a better source. A host can set its own.
 */
const PACE: PaceTarget = { min: 100, max: 165 };

const words = (list: string): string[] => list.split(' ');

/** "This kind of", "another sort of": a noun, not a filler. */
const BEFORE_A_KIND = words(
	'a an the this that these those some any every each one two no what which whatever other another same different new right wrong best first only all of certain special particular',
);

const LANGUAGES: Readonly<Record<string, CoachLanguage>> = {
	en: {
		fillers: [
			...words('um umm uh uhh uhm er erm ah hmm basically actually literally'),
			...['you know', 'i mean', 'sort of', 'kind of', 'or whatever', 'and stuff'],
		],
		fillersNotAfter: {
			'kind of': BEFORE_A_KIND,
			'sort of': BEFORE_A_KIND,
			'you know': words('do did if as would let when before how because than that who all once'),
			'i mean': words('what do did that when if'),
		},
		common: words(
			'about after again also because been before being both could does doing down each even every from have here into just know like made make many more most much need only other over really same should some such than that their them then there these they thing things think this those through very want well were what when where which while will with would your yours going gonna',
		),
		wording: [
			{ phrase: 'you guys', suggestion: 'everyone' },
			{ phrase: 'manpower', suggestion: 'staff' },
			{ phrase: 'man hours', suggestion: 'working hours' },
			{ phrase: 'mankind', suggestion: 'humanity' },
			{ phrase: 'chairman', suggestion: 'chair' },
			{ phrase: 'spokesman', suggestion: 'spokesperson' },
			{ phrase: 'salesman', suggestion: 'salesperson' },
			{ phrase: 'blacklist', suggestion: 'blocklist' },
			{ phrase: 'whitelist', suggestion: 'allowlist' },
			{ phrase: 'grandfathered in', suggestion: 'exempt' },
		],
		pace: PACE,
		syllablesPerWord: 1.5,
	},
	de: {
		fillers: [...words('äh ähm öh öhm hm quasi sozusagen'), 'keine ahnung'],
		common: words(
			'aber alle allem allen aller alles also andere anderen auch beim dann dass dein deine denn deshalb dich diese diesem diesen dieser dieses doch durch eine einem einen einer eines etwas euch euer gegen haben hatte hier immer jede jeden jeder jetzt kann kein keine können machen mehr mein meine mich müssen nach nicht noch nur oder ohne sehr sein seine sich sind über unser unsere unter viel viele wenn werden wieder will wird wurde wurden zwischen',
		),
		wording: [],
		pace: PACE,
	},
	fr: {
		fillers: [...words('euh heu ben bah'), 'du coup', 'tu vois', 'vous voyez'],
		common: words(
			'alors aussi autre autres avec avoir cela cette ceux chaque comme dans depuis donc elle elles encore entre être faire fait leur leurs mais même moins nous parce pour plus pouvoir puis quand quel quelle sans sera sont sous tous tout toute toutes très vers votre vous',
		),
		wording: [],
		pace: PACE,
	},
	es: {
		fillers: [...words('eh ehh em mmm digamos'), 'o sea'],
		common: words(
			'algo ante antes aquí cada como cuando desde donde dónde ellas ellos entonces entre esta estamos están estar este esto estos había hace hacer hasta mucho muchos nada nosotros otra otras otro otros para pero poder porque puede pueden quien sido siempre sobre también tiene tienen toda todas todo todos tras unos usted ustedes vamos',
		),
		wording: [],
		pace: PACE,
	},
};

/** The lists for a language tag ("en-GB" uses "en"), or `undefined` when there are none. */
export function coachLanguage(tag: string): CoachLanguage | undefined {
	const [base = ''] = tag.toLowerCase().split(/[-_]/u);
	return Object.hasOwn(LANGUAGES, base) ? LANGUAGES[base] : undefined;
}
