# Security lint

Code scanning (CodeQL in `.github/workflows/security.yml`) has raised a few hundred alerts here over time, almost all of the same dozen kinds. The security lint catches those shapes before they are committed. It is oxlint with two plugins, configured in `scripts/lint/security.oxlintrc.json`:

- `eslint-plugin-regexp`'s `no-super-linear-backtracking`: a regular expression whose quantifiers can trade characters, which CodeQL reports as `js/polynomial-redos` or `js/redos`. Its `no-super-linear-move` would also catch the trailing-whitespace shape but flags every unanchored pattern (over 600 here), so `security/no-unanchored-trailing-match` covers that shape alone.
- `scripts/lint/security-plugin.mjs`, one rule per CodeQL query:

| Rule                                         | CodeQL query                                                      | Flags                                                                                                                                                                                                                                                                             |
| -------------------------------------------- | ----------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `security/no-url-substring-check`            | `js/incomplete-url-substring-sanitization`                        | `includes`/`indexOf` of a URL or host name, including a module constant that holds one; `startsWith` of a URL that stops at its host (`'https://example.com'`, which `https://example.com.attacker.example` also starts with); `endsWith` of a host name without its leading dot  |
| `security/no-identity-replacement`           | `js/identity-replacement`                                         | `replace` whose replacement is the text it matches                                                                                                                                                                                                                                |
| `security/no-incomplete-escape`              | `js/incomplete-sanitization`                                      | `replace` of a quote, backslash, `<`, `>` or `&` by a string or a regular expression without `g`                                                                                                                                                                                  |
| `security/no-message-without-origin-check`   | `js/missing-origin-check`                                         | a `message` listener on `window`, `self` or the global scope (including local `const` aliases) whose inline or locally named handler never reads `origin` or `source`                                                                                                             |
| `security/no-incomplete-url-scheme-check`    | `js/incomplete-url-scheme-check`                                  | a `javascript:` test that does not cover `vbscript:` too                                                                                                                                                                                                                          |
| `security/no-loose-host-regexp`              | `js/regex/missing-regexp-anchor`, `js/incomplete-hostname-regexp` | a host name with an unescaped `.` in a regular expression, or an unanchored host test                                                                                                                                                                                             |
| `security/no-prototype-polluting-assignment` | `js/prototype-polluting-assignment`                               | a write or `delete` through two dynamic keys (`o[a][b] = v`), or through a variable read that way (`const c = o[a][b]; c.p = v`); index-like names (`i`, `row`, `pos[0]`, a `for` counter) pass, except a parameter of an exported function, which CodeQL treats as library input |
| `security/no-insecure-randomness`            | `js/insecure-randomness`                                          | `Math.random()` stored under a name such as token, secret, nonce, key or session                                                                                                                                                                                                  |
| `security/no-predictable-temp-path`          | `js/insecure-temporary-file`                                      | `join(tmpdir(), name)` outside `mkdtemp`                                                                                                                                                                                                                                          |
| `security/no-regex-markup-removal`           | `js/incomplete-multi-character-sanitization`, `js/bad-tag-filter` | `replace(/<.../, '')` outside a repeat-until-stable loop                                                                                                                                                                                                                          |
| `security/no-unanchored-trailing-match`      | `js/polynomial-redos`                                             | an unanchored pattern that opens with an unbounded whitespace run and ends at `$` (`/\s*:\s*$/`), retried from every character of a long run; start it with `(?<!\s)`, trim first, or anchor it                                                                                   |

The `security/no-dynamic-option-copy` rule complements CodeQL's remote property injection check. It flags a public options object's values copied under the same computed keys in an `Object.keys` loop. Use explicit, validated fields for closed option schemas. It is a syntactic check, not a general taint analysis.

The rules are syntactic: they cannot follow data, so they flag the shape that produced real alerts and leave the data-flow queries (`js/html-constructed-from-input`, `js/xss-through-dom`) to CodeQL. Tests feed hostile input on purpose, so most rules are off in `*.test.*`, `__tests__`, `test-support` and `e2e`; `no-url-substring-check` stays on there, because code scanning reports it in tests too (compare a relationship type exactly with `relatesType` from `test-support/security-corpus/rels`, and a host with `new URL(...).host` or `.origin`). The GitHub Actions alerts from Scorecard (unpinned actions, token permissions) are covered by zizmor in `workflow-lint.yml`.

For window messaging, validate the expected sender origin or window before handling data. The VBA bootstrap inside a **dedicated** worker instead receives browser-delivered messages from its owner over the [implicit MessagePort](https://html.spec.whatwg.org/multipage/workers.html#dedicated-workers-and-the-worker-interface). It checks `isTrusted`, the expected null `source`, and the one-shot port handoff shape. A missing source on its own is not an origin check for a window, and reading `origin` or `source` is not proof that a listener enforces a guard.

## Running it

```sh
bun run lint:security                                # every tracked file, against the baseline
node scripts/lint/security-lint.mjs path/to/file.ts  # some files
node scripts/lint/security-lint.mjs --update         # record a smaller baseline after a fix
```

CI runs it on every change (`security-lint` in `ci.yml`), and so does `bun run verify`.

## The baseline

`scripts/lint/security-baseline.json` counts the findings each file had when a rule was added, so the check fails on new findings only. It may only shrink: a full run fails when a file now has fewer findings than recorded (run `--update` and commit the smaller file), and `--update` refuses to record more. Fix a new finding rather than recording it; for a genuine false positive, disable the rule on that line with `// oxlint-disable-next-line security/<rule> -- why it is safe`.

## Hooks

- **Claude Code** runs `scripts/lint/lint-changed.mjs` after every edit (`.claude/settings.json`, a `PostToolUse` hook): oxlint's errors and the security lint on the file just written. A finding is handed back to the agent to fix before it goes on.
- **git**: a maintainer can run the same checks on staged files from a local, uncommitted `$(git rev-parse --git-common-dir)/hooks/pre-commit` that calls `node scripts/lint/lint-changed.mjs --staged`.

## Adding a rule

When a code scanning alert shows a new kind of defect, fix it, then add a rule to `security-plugin.mjs` for the shape if a syntactic rule can catch it, with a flagged and an allowed case in `security-lint.test.mjs`. Turn it on in `security.oxlintrc.json` and run `--update --allow-growth` once to baseline the existing findings, in the same commit.
