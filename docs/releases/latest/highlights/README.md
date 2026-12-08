# Release highlights

Each Markdown file here (except this one) is one highlight of the generated
[What's new in OOXML](https://christophervr.github.io/ooxml/releases/latest/) post, the first
entry of the [release notes hub](https://christophervr.github.io/ooxml/releases/). The post is
rebuilt from the package changelogs on every Pages build (`scripts/release/latest-post.mjs`); a
highlight adds the prose and pictures a changelog line cannot carry.

Write one in the same commit as a user-visible feature or fix that deserves more than its
changelog line (see "Release highlights" in `AGENTS.md`). Name the file after the change
(`word-email-import.md`); readers never see the name.

```markdown
---
title: Import email messages
product: suite
date: 2026-12-04
---

Open `.eml` and Outlook `.msg` messages and print them to PDF. Attachments are listed under the
message and stay in the file.

![A message opened in the suite](../assets/email-import.webp)

_An Outlook message with two attachments._

Learn more: [Email messages](../../../shared/email.md)
```

- `product` is `word`, `excel`, `powerpoint`, `visio`, `teams`, `vba` or `suite`; it picks the chapter.
- `date` is the day the change lands on `main` (`YYYY-MM-DD`). A highlight dated on or before the
  newest crafted post (`docs/releases/<name>.md`) is left out, since that post covers it: fold it
  into the post and delete it when you write one.
- Pictures and recordings go in `../assets/` (WebP for stills; a GIF with a `.poster.webp` beside
  it for motion), captured from the real app; keep each under 1 MiB. A highlight without a
  picture is fine.
- Write in the voice of the crafted posts: what the reader can now do, plainly, without claiming
  Office parity the parity checklist does not support. No em-dashes.

`node scripts/release/build-release-notes.mjs <out>` builds the post locally
(`<out>/releases/latest/`), and `bun run test:scripts` checks every highlight's front matter.
