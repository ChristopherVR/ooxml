# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this package, newest first. Major releases are written by hand; the other
entries are generated from [Conventional Commits](https://www.conventionalcommits.org).

## [3.11.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.11.1) - 2027-01-02

### Bug Fixes

- **visio:** Draw large curves and curves with many points ([2beabaa](https://github.com/ChristopherVR/ooxml/commit/2beabaa538d9cedf73754a043a82a10e26bf752b))
- **visio:** Keep a large curve that has to be sampled ([b60cc18](https://github.com/ChristopherVR/ooxml/commit/b60cc18b9ecae8a2640c08fa6fa4a227b243ce04))
- **visio:** Draw elliptical arcs with a negative ratio or a ratio of 0 ([6c3916e](https://github.com/ChristopherVR/ooxml/commit/6c3916edf8ba700228d12dec14af247fd5a59bab))
- **visio:** Keep the bends of a straight connector ([385d1d9](https://github.com/ChristopherVR/ooxml/commit/385d1d9fe612d128eba73eadbffadb7f4a9a82a5))
- **visio:** Draw polylines and curves whose points are formulas ([f913271](https://github.com/ChristopherVR/ooxml/commit/f913271dbf0f74668b807c9fdc25f10672ab8580))
- **visio:** Open drawings with many or large curves ([4da7d30](https://github.com/ChristopherVR/ooxml/commit/4da7d30be3ae3c663b5a71bee739ed786a1e8cc1))
- **visio:** Draw line jumps on and over bent straight connectors ([fc4f796](https://github.com/ChristopherVR/ooxml/commit/fc4f7961292bc88805252829fedcfef46943ed26))
- **visio:** Start dashes at the last piece of a quadratic curve ([d01a6e7](https://github.com/ChristopherVR/ooxml/commit/d01a6e7e9125361d5473bc78d75069c65c89a6cf))
- **visio:** Keep the corner at which a saved line jump ends ([7703b3c](https://github.com/ChristopherVR/ooxml/commit/7703b3cb614d8af625c638c78763633fe7f035d5))
- **visio:** Leave out members that were deleted from an instance ([7c1ec7b](https://github.com/ChristopherVR/ooxml/commit/7c1ec7b743e6cafe58745cd1798a16efe5f49ad7))
- **visio:** Draw an instance inside another instance of its master ([d569e13](https://github.com/ChristopherVR/ooxml/commit/d569e1309c2d7a382c031e2d033f0d0203aee462))
- **visio:** Use the colours of a theme made by the user ([9e0e0b3](https://github.com/ChristopherVR/ooxml/commit/9e0e0b3aaaa9fe2e4c7e7644907a4abdb043528c))
- **visio:** End a gradient where its stops go back ([fe4b609](https://github.com/ChristopherVR/ooxml/commit/fe4b60982057e1c26438febaa2ff4462ebb3fd3b))
- **visio:** Span gradients over the group a shape uses ([a72f63e](https://github.com/ChristopherVR/ooxml/commit/a72f63e0bd9f68ff68417bb7715b58d9f514c4c1))
- **visio:** Draw form controls ([56bd22b](https://github.com/ChristopherVR/ooxml/commit/56bd22b1c06bdaabff5700f16556acc5a0e77099))
- **visio:** Keep the thin lines of embedded pictures visible ([278521c](https://github.com/ChristopherVR/ooxml/commit/278521c48a824a9d55fb821ce925f21dc8a69a59))
- **visio:** Read the lines of a damaged picture in one go ([a6bd0e0](https://github.com/ChristopherVR/ooxml/commit/a6bd0e01a3ea7dc62e9ae6b94891abe475d7bd92))
- **visio:** Keep a shape that has the number of a deleted member ([5bce5a9](https://github.com/ChristopherVR/ooxml/commit/5bce5a984083a6582a9cc5834737887d75eeaa7f))
- **visio:** Scale the matrix of a gradient that spans its group ([50e6385](https://github.com/ChristopherVR/ooxml/commit/50e63852af167948f274976c00bcc1a02b75517b))
- **visio:** Stop measuring nested groups when time runs out ([21232fb](https://github.com/ChristopherVR/ooxml/commit/21232fb2000e088f74bd5566e3d9ac77de2fc986))
- **visio:** End connectors at the members an instance still has ([631e10b](https://github.com/ChristopherVR/ooxml/commit/631e10bae8dc3b34ba473785f67f7775e1dadc4f))
- **visio:** Keep pages with many sizes of a metafile in their limits ([64c5f52](https://github.com/ChristopherVR/ooxml/commit/64c5f52ffacd03dd8b2386c784ba2cac2a68913b))
- **visio:** Give a text in a shape with a negative size its room ([b5c34b1](https://github.com/ChristopherVR/ooxml/commit/b5c34b1c36a858165827a17f934b5fcb027a1c1f))
- **visio:** Write dates in the language of the text ([8da17cb](https://github.com/ChristopherVR/ooxml/commit/8da17cbfc13387ddf2413a960b207ca152c7ecbb))
- **visio:** Keep the width of bold text in fonts without a bold ([6eea818](https://github.com/ChristopherVR/ooxml/commit/6eea8189e923b8dd36bb00e85bc36ce63295c9a3))
- **visio:** Draw a missing font in the other font its text names ([92a4a04](https://github.com/ChristopherVR/ooxml/commit/92a4a04d67a8ea3fed28f205e70c659ece87c0fc))
- **visio:** Keep text at a tab stop inside the right edge ([4d27d15](https://github.com/ChristopherVR/ooxml/commit/4d27d15de21e5b44ede9849dd6146118d1017640))
- **visio:** Keep tab stops that lie in the right indent ([d7a5c44](https://github.com/ChristopherVR/ooxml/commit/d7a5c4416946928cee6ffa0e7b5cc0c102334e7c))
- **visio:** Keep the saved text of dates in languages not known ([ac981f5](https://github.com/ChristopherVR/ooxml/commit/ac981f5b216f03965c4850c39586eea2cb23f178))
- **visio:** Export pages full of text in fonts with long lists ([24eea63](https://github.com/ChristopherVR/ooxml/commit/24eea63ae6f62bec419eb7ccb880d639ce6f12a8))
- **pdf:** Paint the shapes of an SVG by what their groups say ([5ffd366](https://github.com/ChristopherVR/ooxml/commit/5ffd366043ed11ad8c8326e60fa55e36ed01cfde))
- **pdf:** Cast shadows in the current color of a group ([9606e70](https://github.com/ChristopherVR/ooxml/commit/9606e70209ab0c25021d9abdf491dd2c4ccb4c9c))
- **pdf:** Find the paint around shapes in many nested groups ([55f53db](https://github.com/ChristopherVR/ooxml/commit/55f53db936fee5d4d3a970966e0404f4c501428f))
- **deps:** Update emf-converter to 5.3.0 ([2b02b48](https://github.com/ChristopherVR/ooxml/commit/2b02b48b1136f34147e3a377a993113a58a391df))

### Performance

- **visio:** Write quadratic and straight curves as they are too ([b5f826e](https://github.com/ChristopherVR/ooxml/commit/b5f826e134396e60228e89f717cae3e67d55956d))
- **pdf:** Keep spaced metafile text as one element ([134d046](https://github.com/ChristopherVR/ooxml/commit/134d0463539ee78b64dfc677207af8bea8572777))

### Refactor

- **visio:** Simplify the comparison and the units of field values ([66a33ce](https://github.com/ChristopherVR/ooxml/commit/66a33ce588b367f9e4b89c7cbe5ef72b1e931098))

### Testing

- **visio:** Check form controls in a drawing made with Visio ([f6e06f1](https://github.com/ChristopherVR/ooxml/commit/f6e06f16510a0d688a693cab96cb3f2316e2730c))

## [3.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.11.0) - 2027-01-01

### Features

- **xlsx:** Share embedded documents across workbook editors ([b704526](https://github.com/ChristopherVR/ooxml/commit/b70452665b8fc7fd753f71093a7836fdb32b143b))

### Bug Fixes

- **xlsx:** Copy embedded office files within a workbook ([ae9217b](https://github.com/ChristopherVR/ooxml/commit/ae9217b845616b69d9728b43fdac7d92eb3be562))
- **xlsx:** Enforce sheet limits before sharing embedded files ([4a58047](https://github.com/ChristopherVR/ooxml/commit/4a5804769b4470b45f219ea631db821de243c603))
- **docx:** Restore rows when peers empty a shared table ([6d25726](https://github.com/ChristopherVR/ooxml/commit/6d25726ff45314d5f9fafacb6515149d86362952))
- **xlsx:** Preserve edits while shared attachments are pending ([0556d93](https://github.com/ChristopherVR/ooxml/commit/0556d938a24665a668ace64a9ff3ee5b932323cc))
- **docx:** Align shared table edits after overlapping undo ([1b3bcd1](https://github.com/ChristopherVR/ooxml/commit/1b3bcd1321894963666720b4749cba7b40d43157))
- **docx:** Inspect hidden floating VML pictures ([ec96304](https://github.com/ChristopherVR/ooxml/commit/ec96304be7240925cb4eb5232cb709598758755a))
- **xlsx:** Match displayed filter values and calendar dates ([41fac08](https://github.com/ChristopherVR/ooxml/commit/41fac0808eba24ea876e4540e08179bd66817090))
- **xlsx:** Match japanese punctuation in the shared file notice ([32b00da](https://github.com/ChristopherVR/ooxml/commit/32b00da2950b1a0f58aa56e71d812b1e860dbdb6))

### Performance

- **docx:** Keep shared table widths with their columns ([9a37b7e](https://github.com/ChristopherVR/ooxml/commit/9a37b7e1e450223995c80a45ae67a74f3842bd7d))
- **xlsx:** Read date groups without loading image decoders ([9970c60](https://github.com/ChristopherVR/ooxml/commit/9970c6048ab3827abc70fa7ba17289c01bfa3892))

## [3.10.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.10.1) - 2027-01-01

### Bug Fixes

- **pptx:** Keep __proto__ keys of a JSON deck as ordinary entries ([edbaec5](https://github.com/ChristopherVR/ooxml/commit/edbaec52c5c13a09e4a076ef23041f50fa7025bb))
- **xlsx:** Restore shared sheet names on undo after a rename ([742ea25](https://github.com/ChristopherVR/ooxml/commit/742ea255b9faf62412042d294b68ea84d802564c))
- **visio:** Keep enlarged EMF hairlines one pixel wide ([d2a1d5c](https://github.com/ChristopherVR/ooxml/commit/d2a1d5c59aae8cdeeac2e158edc5addb1e2f9659))
- **visio:** Keep shared data links through refresh and import ([04ce684](https://github.com/ChristopherVR/ooxml/commit/04ce684d39d14fc853a78fde40ea11ad60dfc2a7))
- **xlsx:** Restore references after a shared sheet rename ([658a378](https://github.com/ChristopherVR/ooxml/commit/658a37850a21a8e3445738ba4a44fe05eaee014a))
- **docx:** Align shared table rows after a co-author leaves ([c106705](https://github.com/ChristopherVR/ooxml/commit/c1067055d31e67b02d8c355551ab350d2fa25ba5))
- **xlsx:** Keep references off a reused tab during deletion ([2afe20c](https://github.com/ChristopherVR/ooxml/commit/2afe20cd9a5a232b04b4eb66d5cee34c59aee1dc))
- **xlsx:** Follow shared formula targets across tab collisions ([d7dec48](https://github.com/ChristopherVR/ooxml/commit/d7dec48bdd2c011d7fb84287a9c965a14de43bd8))
- **visio:** Report data links lost during a shared refresh ([d769fc2](https://github.com/ChristopherVR/ooxml/commit/d769fc2338aab41a1585a911eec27df71cfbab54))
- **docx:** Keep shared table repairs stable through later edits ([f18136e](https://github.com/ChristopherVR/ooxml/commit/f18136e823b42c4677a39c2d7f86d20ca3ff474e))

### Other

- Integrate collaboration fixes and Visio pen widths ([abcc042](https://github.com/ChristopherVR/ooxml/commit/abcc0427e738644c8b68170bd9af9005410548bc))

### Performance

- **xlsx:** Trim whitespace from loader and collaboration bundles ([fc5a314](https://github.com/ChristopherVR/ooxml/commit/fc5a3146896f3b86a8217642046c6c69de159e99))

### Testing

- **xlsx:** Cover a third editor during shared sheet recovery ([e70fa2b](https://github.com/ChristopherVR/ooxml/commit/e70fa2b80192400aa6b2aabf4b3bc1f83f6d823d))

## [3.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.10.0) - 2026-12-31

### Features

- **automation:** Apply batches of Word edits, tracked or not ([c07f6a3](https://github.com/ChristopherVR/ooxml/commit/c07f6a380362f26973aa58f8c6b213fd76d70192))
- **automation:** Review workbook edits one by one ([0213a07](https://github.com/ChristopherVR/ooxml/commit/0213a07616c55e7f7051335ff94154b5f978f62d))
- **automation:** Create and review editable Office files over MCP ([8eb6da3](https://github.com/ChristopherVR/ooxml/commit/8eb6da36417fb31730807c8ef0a725e3bf1354a4))
- **pptx:** Build decks from a design that follows the theme ([8199cd3](https://github.com/ChristopherVR/ooxml/commit/8199cd3d2b6aead12301aaa44f8b2e82cad2f2f2))
- **pptx:** Design the presentations made from an outline ([4b29907](https://github.com/ChristopherVR/ooxml/commit/4b299071a6b227e877a75d50b11059e374b86e8b))
- **ui:** Build the Accessibility options and tidy Customize Ribbon ([637e6a1](https://github.com/ChristopherVR/ooxml/commit/637e6a1c09870be86072180fa45c63ececbf3bd9))

### Bug Fixes

- **automation:** Report all a workbook edit loses or cannot write ([56a8440](https://github.com/ChristopherVR/ooxml/commit/56a84402443fb3a1f40f0adaf8a2447aec1083da))
- **automation:** Refuse Word edits that lose a comment or do nothing ([e21a4b4](https://github.com/ChristopherVR/ooxml/commit/e21a4b43e1a676be3d645c95f0b522600228b418))
- **pptx:** Keep edits to layout artwork on their own slide ([a6bd028](https://github.com/ChristopherVR/ooxml/commit/a6bd028a2a61ce71ebe6fdc1cc52ca8f89bd0cec))
- **xml:** Recognize chart nodes across Office package entry points ([8f56709](https://github.com/ChristopherVR/ooxml/commit/8f567091db3814b8839d62367a32308503ef8e38))
- **automation:** Preserve identifiers in AI workbook drafts ([916881e](https://github.com/ChristopherVR/ooxml/commit/916881ed80bf1bcea00f3bc034ea832ab70fd5fe))
- **automation:** Name Office documents in MCP prompt titles ([addeeb4](https://github.com/ChristopherVR/ooxml/commit/addeeb4d43c481eeedad793bf467717d64d3a949))
- **ui:** Show TIFF pictures in Word and Excel ([6ef30cc](https://github.com/ChristopherVR/ooxml/commit/6ef30cc292ec9a11d9bebe52fa99472064ff06fd))
- **pdf:** Join Arabic letters of curved WordArt ([d6adba4](https://github.com/ChristopherVR/ooxml/commit/d6adba4f5d424e4bf32c269e823c2ad8728e726c))
- **deps:** Require patched node-forge versions ([3bc3d17](https://github.com/ChristopherVR/ooxml/commit/3bc3d176be3feab9bf42c9664555c5e45de10e46))
- **chart:** Keep series order with reversed bar categories ([b5d11ae](https://github.com/ChristopherVR/ooxml/commit/b5d11ae8fde8da20eab2cd9e49d8bb210fdd1dad))
- **text:** Measure Cambria, Georgia and Trebuchet in exports ([3c763cc](https://github.com/ChristopherVR/ooxml/commit/3c763cc8003d861f59a60b354166eda6182d43e7))
- **pptx:** Resolve table style text and background colours ([7ed6483](https://github.com/ChristopherVR/ooxml/commit/7ed6483384df8f4ba072f6eb59902be8a25ba16c))
- **pptx:** Ignore layout artwork in the accessibility check ([7559dd5](https://github.com/ChristopherVR/ooxml/commit/7559dd548772a612f709bcbc378886eeb4e37f56))
- **pptx:** Read table numbers in linear time when laying out decks ([81ec721](https://github.com/ChristopherVR/ooxml/commit/81ec721d97f1aaa44f5eb4b3db5bd40acf1c9ca2))
- **pptx:** Keep the markup of empty layout placeholders unchanged ([b21c531](https://github.com/ChristopherVR/ooxml/commit/b21c531fbb67f304c6bc11861bae0c13a268fdc2))
- **pptx:** Find slide titles by placeholder in the checker ([f508035](https://github.com/ChristopherVR/ooxml/commit/f508035197d126dc4dc401d0f3fa89353cc1280b))

### Performance

- **pptx:** Load the presentation outline builder on first use ([a1854f6](https://github.com/ChristopherVR/ooxml/commit/a1854f67c1de34463d556ad7fc55553128959b13))

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

### Testing

- **visio:** Open a drawing with a picture part over 16 MiB ([968d66a](https://github.com/ChristopherVR/ooxml/commit/968d66a3f6ad13f4c992a000872233ad386a4a2f))
- **pptx:** Expect a slide's own copy of layout artwork ([56bfd8a](https://github.com/ChristopherVR/ooxml/commit/56bfd8ae55cf700428e64e910bcbebe62af15cdd))
- **pptx:** Cover table style colours of a dark master ([335e18d](https://github.com/ChristopherVR/ooxml/commit/335e18d5923486a3e7d830beccb2ad21cc2790f3))
- **pptx:** Find a designed slide's title and body by their text ([220f4e7](https://github.com/ChristopherVR/ooxml/commit/220f4e72b97db1f4f550fab49f07794ecacd8cc0))

## [3.9.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.9.1) - 2026-12-30

### Bug Fixes

- **docx:** Write a valid opt-out for repeating table headers ([df821ac](https://github.com/ChristopherVR/ooxml/commit/df821ace7dc8c41ccc5172b4a5316bf18c590e29))
- **pptx:** Keep inherited bullets in slide master order ([7b9fcda](https://github.com/ChristopherVR/ooxml/commit/7b9fcda4aba07df2ff8235b2565d5b234c355c34))
- **visio:** Separate page and shape styles for SVG export ([edf9f6a](https://github.com/ChristopherVR/ooxml/commit/edf9f6a7a2b86a097ce86230e124836735cab27f))
- **pptx:** Save the hidden flag of a native group ([77a40eb](https://github.com/ChristopherVR/ooxml/commit/77a40eb9013a2a7504486ca54a65805713f7df2d))
- **docx:** Write a boolean header opt-out in Strict files ([84ba45a](https://github.com/ChristopherVR/ooxml/commit/84ba45aaa19fd22a82a2a2629cb5895030ad69eb))
- **visio:** Keep the formatting of earlier stencils and pages ([a2ee643](https://github.com/ChristopherVR/ooxml/commit/a2ee643f0e659ac1635127e76db2468a355f0a2c))

### Testing

- **visio:** Check which limit stopped each metafile ([bb33a1e](https://github.com/ChristopherVR/ooxml/commit/bb33a1e4c41a96c431b2098bbb75cc511d526cdc))

## [3.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.9.0) - 2026-12-30

### Features

- **visio:** Write numbers for the language of the reader ([f872a88](https://github.com/ChristopherVR/ooxml/commit/f872a88237c6fa15c39e754f17050b9441540acb))

### Bug Fixes

- **visio:** Show dates that Visio saves as plain numbers ([4cf38da](https://github.com/ChristopherVR/ooxml/commit/4cf38da55fe3b6405cb0a249f5c66e8847e40e9b))
- **visio:** Follow Visio's language and limits for plain dates ([571e073](https://github.com/ChristopherVR/ooxml/commit/571e073d0876e23a076dbee7474696185f24a82a))
- **drawingml:** Keep edited SmartArt order in Word and Excel ([582a33e](https://github.com/ChristopherVR/ooxml/commit/582a33e343f846f449eb43e6d9a730113315df37))
- **docx:** Remove the workbook of a deleted chart ([5ee0296](https://github.com/ChristopherVR/ooxml/commit/5ee02962080c1eeb3f386ca360357b929a9cc6de))
- **pptx:** Show local pictures in embedded slide previews ([832b894](https://github.com/ChristopherVR/ooxml/commit/832b89440bdaaa575802322e58bfd1b0387584e9))
- **xlsx:** Keep the last shared sheet after conflicting deletions ([07c5860](https://github.com/ChristopherVR/ooxml/commit/07c5860202e8a78ccbb80da084b2a9b9847c4913))
- **visio:** Keep shared pages linked to their masters ([2dfa160](https://github.com/ChristopherVR/ooxml/commit/2dfa1609436789b695d3a2227a4588e7600219a0))
- **docx:** Ask before undo removes shared table text ([2cda2b7](https://github.com/ChristopherVR/ooxml/commit/2cda2b731fdf09a8c8ff6bb4fb708cd29d288673))
- **docx:** Carry tracked formatting through moves in Combine ([a75b4f8](https://github.com/ChristopherVR/ooxml/commit/a75b4f8fb9abff8aa072cd350b8c3dca45fd7e79))
- **pptx:** Undo saved chart pastes on empty or reread layouts ([112cbc4](https://github.com/ChristopherVR/ooxml/commit/112cbc47e678f66d42889d399bc8bc74191b6b40))
- **visio:** Preserve master paths in saved drawing versions ([8954106](https://github.com/ChristopherVR/ooxml/commit/89541065a06bfebf149b8780ac08f22dfd32eefc))
- **visio:** Merge shared data links by recordset and shape ([7a26415](https://github.com/ChristopherVR/ooxml/commit/7a264159690e3c2299056e88cc938e828f7af6ab))
- **xlsx:** Preserve edits and undo history during sheet recovery ([6e392c0](https://github.com/ChristopherVR/ooxml/commit/6e392c0c76f953310cf69ee27ff3d1bca301b178))
- **xlsx:** Recover the last visible sheet after staggered deletions ([da8624d](https://github.com/ChristopherVR/ooxml/commit/da8624dbbc6c191119d89657db30f71c278e1f4a))
- **xlsx:** Apply ribbon font changes to rich text runs ([6369d30](https://github.com/ChristopherVR/ooxml/commit/6369d30beb0e5587b630c0a27e759b6e9559cdcf))
- **visio:** Move shapes along the free axis of a guarded redirect ([e50da09](https://github.com/ChristopherVR/ooxml/commit/e50da090ffe066fcaa5fe8cf93f69ed647ccec55))
- **pptx:** Wrap long words in SVG and PDF exports ([ec586ce](https://github.com/ChristopherVR/ooxml/commit/ec586cecf4022b702e4ecb5adbccca57ec13479c))
- **chart:** Keep parent labels on multilevel category axes ([9f0f1dd](https://github.com/ChristopherVR/ooxml/commit/9f0f1dd02eb831773c127835d0db02ca6475e758))
- **pptx:** Keep words intact in zero-width SVG fallbacks ([c853037](https://github.com/ChristopherVR/ooxml/commit/c8530370987aed8e0bca4f101720114f160da7de))
- **visio:** Show a shape's own field value instead of the master's text ([1873443](https://github.com/ChristopherVR/ooxml/commit/1873443b8e98965b85faea80f1e96032dd1ced47))
- **visio:** Write amounts of money with their currency ([d7b1040](https://github.com/ChristopherVR/ooxml/commit/d7b1040194959136af7d6941fac5fcb2df7a6b9d))
- **visio:** Keep sign, unit and language of field values ([f7f6b71](https://github.com/ChristopherVR/ooxml/commit/f7f6b7183c5d690602d752eeee50d817776f1543))

### Performance

- **visio:** Load page rename and duplicate on demand ([514a269](https://github.com/ChristopherVR/ooxml/commit/514a269bfdd6de0f9915021cb7183848ffd2cbd5))

### Refactor

- **pptx:** Share table run conversion without loading the editor ([a5084d9](https://github.com/ChristopherVR/ooxml/commit/a5084d9e81b15ffc5aa003e87de748d735d847e4))
- **visio:** Write values in one place ([1de0a19](https://github.com/ChristopherVR/ooxml/commit/1de0a1918c57c1cbb7845fcfcca246af648e5276))

## [3.8.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.8.1) - 2026-12-30

### Bug Fixes

- **visio:** Preserve 3d turns, flat labels and face drawing order ([e96261e](https://github.com/ChristopherVR/ooxml/commit/e96261e0de5efc043426417c858718f3ee5fe718))
- **visio:** Follow custom pattern references across pages ([e7eb9bf](https://github.com/ChristopherVR/ooxml/commit/e7eb9bf6a2497eb40a9f346390893185e5974a6e))
- **visio:** Light pictures and carry their colours over bevels ([aaabf12](https://github.com/ChristopherVR/ooxml/commit/aaabf1230bf4e5cd1ced010480dd66ff3fca871e))
- **visio:** Resolve custom patterns selected by fallback formulas ([d7eed2f](https://github.com/ChristopherVR/ooxml/commit/d7eed2f30bda8176b0d439a3e03faf58bb5f01b9))
- **visio:** Centre turned groups on the drawing inside them ([32dad7a](https://github.com/ChristopherVR/ooxml/commit/32dad7a98d5f335cc6696527ca425e3f86e86abb))
- **visio:** Place flipped labels when measuring turned groups ([52dd718](https://github.com/ChristopherVR/ooxml/commit/52dd7182150c87ec0edc598beef1e9f5c863dc73))
- **visio:** Project shadows and preserve pictures at depth ([5f3b9fe](https://github.com/ChristopherVR/ooxml/commit/5f3b9fe0b6e3c8949d30754857b7e58f2d061703))
- **visio:** Check full labels before measuring a single line ([d0111d1](https://github.com/ChristopherVR/ooxml/commit/d0111d113d5df55cc2b7268373a50f63ea25c0ce))
- **visio:** Keep frameless pictures in drawing order on flat panels ([2a7dfed](https://github.com/ChristopherVR/ooxml/commit/2a7dfed1e3c1fe76fb5506cbe62139d64c085694))
- **visio:** Catch errors in nested pattern formulas ([aedaa90](https://github.com/ChristopherVR/ooxml/commit/aedaa90f119b57c2b28a9695aba96eaca9c5c004))
- **visio:** Preserve error kinds and booleans in pattern names ([4c9099c](https://github.com/ChristopherVR/ooxml/commit/4c9099c77cff3e737cf3dc3e9976452dbb6523e2))
- **visio:** Turn 3-D shapes past half a turn as Visio does ([84a58c1](https://github.com/ChristopherVR/ooxml/commit/84a58c13b386ef0f36d9fe894184ee4bb51fde58))
- **visio:** Take inherited cells of a style from the style it is based on ([4af3602](https://github.com/ChristopherVR/ooxml/commit/4af3602bf390fcd32ec3c8da38dba66466a66c4a))
- **visio:** Regression: hide what lies inside another 3-D solid ([895af5b](https://github.com/ChristopherVR/ooxml/commit/895af5b52fe5324ab3aa3d2e1f3ea9222fb875f9))
- **visio:** Give a text with a negative margin more room, as Visio does ([961f645](https://github.com/ChristopherVR/ooxml/commit/961f645861f98adfb158f7787ae14e6f71380cb2))
- **visio:** Read cell values that Visio saves as the text in the cell ([9dd6960](https://github.com/ChristopherVR/ooxml/commit/9dd696084f1283a73010d9021ee2a0d6ae54578e))
- **visio:** Clear CDATA values and preserve cell annotations ([571e203](https://github.com/ChristopherVR/ooxml/commit/571e203851163431f356835808257bbde55e917c))
- **visio:** Clip 3-D members against visible faces in one pass ([4595585](https://github.com/ChristopherVR/ooxml/commit/459558505c954dd7c02df21e2de1eb87a7825227))
- **visio:** Fit indents and tabs to labels with signed margins ([7c4b4f4](https://github.com/ChristopherVR/ooxml/commit/7c4b4f4d9a5fb6690ecea28ca698e15b39f5629c))
- **visio:** Match equivalent turns in the rotation gallery ([dde1585](https://github.com/ChristopherVR/ooxml/commit/dde158543386535d897082be33c3f24328617e78))
- **visio:** Tint inset solids through translucent panels ([c783172](https://github.com/ChristopherVR/ooxml/commit/c783172582f1d4e881559244de18e640552ed885))

### Other

- Integrate Visio pull requests #1196 through #1200 ([5e21d0c](https://github.com/ChristopherVR/ooxml/commit/5e21d0c9114e0e3ed1c829ab381c7ee0427b2147))

## [3.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.8.0) - 2026-12-29

### Features

- **email:** Print BMP and TIFF pictures in message PDFs ([6b9e529](https://github.com/ChristopherVR/ooxml/commit/6b9e52911efd80240c5dfe547801018e94fb8432))
- **visio:** Put connectors where Visio puts them ([7f04de9](https://github.com/ChristopherVR/ooxml/commit/7f04de9f50ebfc95a5419466cf280a439bb70965))
- **visio:** Move lines of routable masters with several paths ([b260cc9](https://github.com/ChristopherVR/ooxml/commit/b260cc9effade1332418f20d56cd1584d49be496))
- **visio:** Lay lists out and fill them as Visio does ([b8fed03](https://github.com/ChristopherVR/ooxml/commit/b8fed0366a23abcbceabdaf557ecfa98972e8652))
- **visio:** Paint 3-D shapes in the light of Visio 16 ([f6a55d0](https://github.com/ChristopherVR/ooxml/commit/f6a55d0c347cd5c12bb64266f8c23697fbe3189c))
- **visio:** Paint pictures and round gradients in custom patterns ([7c2f283](https://github.com/ChristopherVR/ooxml/commit/7c2f2839dae9f86098a525f59bddc5ec10371f17))
- **visio:** Round the corners of every outline ([6425c4d](https://github.com/ChristopherVR/ooxml/commit/6425c4d1251afc64a375fc01a34e155ac8dc0baa))
- **visio:** Work out text and colour formulas, add rows and cells ([9d78632](https://github.com/ChristopherVR/ooxml/commit/9d78632014db76ae60dabb2845b1103170fc6bf6))
- **visio:** Add rows, tracing and style sheets to the shapesheet window ([66f1778](https://github.com/ChristopherVR/ooxml/commit/66f1778a2040a307b44fb7d64bc818585c2b98ce))
- **visio:** Keep data graphics of stencil shapes and groups in Visio form ([0861b8e](https://github.com/ChristopherVR/ooxml/commit/0861b8e5cbe4ac7fe1d032007d5fb3c9726967e0))
- **visio:** Offer three styles of each data graphic callout ([9dcf851](https://github.com/ChristopherVR/ooxml/commit/9dcf851c4ff958707337b647f1ccf7504b51dd9c))
- **visio:** Work out the operations on outlines of shapes ([800d364](https://github.com/ChristopherVR/ooxml/commit/800d364f7cd416965107252de2084e9a314f8c64))
- **visio:** Add operations and behavior to the developer tab ([e9ee561](https://github.com/ChristopherVR/ooxml/commit/e9ee561ee56c0a2d67e057485a82d9d1d65aedf2))
- **pptx:** Take a picture as the table background ([92c7620](https://github.com/ChristopherVR/ooxml/commit/92c76203edadf4ba3cfb7b47723446a898ed56a8))
- **pptx:** Add Table Design Shading textures with tiled cell fills ([f3fa717](https://github.com/ChristopherVR/ooxml/commit/f3fa717c8548dc1738b547a611153424e58338ae))
- **pptx:** Keep the links of words converted to SmartArt ([7d073ad](https://github.com/ChristopherVR/ooxml/commit/7d073ad2c7cbc4ceef9db48d389ba3153b71b28c))
- **pptx:** Resize and reshape SmartArt that has no drawing yet ([fdb0c57](https://github.com/ChristopherVR/ooxml/commit/fdb0c57c02c6a2daaa58cb83646701eb29e0b991))
- **pptx:** Take EMF, WMF and TIFF pictures in Picture Format ([01342ee](https://github.com/ChristopherVR/ooxml/commit/01342ee651578576ca781e4660f62e7ae9d7f557))
- **pptx:** Fingerprint the slides of a shared room ([61086d6](https://github.com/ChristopherVR/ooxml/commit/61086d670e0daadd7f829a2df2f658cc7443aaf1))
- **pptx:** Offer four more layouts in Convert to SmartArt ([7e310ea](https://github.com/ChristopherVR/ooxml/commit/7e310ea9c810943a333bd29261727a817d96c8f0))

### Bug Fixes

- **visio:** Find the master of a custom pattern as Visio does ([857ca30](https://github.com/ChristopherVR/ooxml/commit/857ca305c8fe91cfd22652f9cdd06d5c190178b3))
- **visio:** Turn the shadow of a text in 3-D with it ([fd24c29](https://github.com/ChristopherVR/ooxml/commit/fd24c2988f0579c3c28f9640a95673dde2246a13))
- **visio:** Round the corners of straight lines at any angle ([031248e](https://github.com/ChristopherVR/ooxml/commit/031248e169c06c4031bd91a5b23eec84e11f5a6c))
- **visio:** Limit the name of a custom pattern, follow more formulas ([41ef93e](https://github.com/ChristopherVR/ooxml/commit/41ef93edaf8c20b358f52f443733d0227e567c1c))
- **visio:** Cast the shadow of flat text as Visio 16 does ([4a0be9d](https://github.com/ChristopherVR/ooxml/commit/4a0be9d10e245bce3a9653db15697005a92fd5dc))
- **docx:** Keep RTF bitmaps in Word and email imports ([a6cea66](https://github.com/ChristopherVR/ooxml/commit/a6cea662d3f062c3d05913347812d1d3b0771f97))
- **visio:** Move shapes on level connectors of metric drawings ([1bccd15](https://github.com/ChristopherVR/ooxml/commit/1bccd152d16b347408326efc4754f63f9046374b))
- **visio:** Glue the line of an assistant to its side ([4127b94](https://github.com/ChristopherVR/ooxml/commit/4127b94cd8348a2e56058490561af506b64d11de))
- **visio:** Bound the search for a free connector lane ([72e5068](https://github.com/ChristopherVR/ooxml/commit/72e5068e1d43d9146fbbf3d774b1f5359709cc1b))
- **visio:** Turn and jog connectors by the page style as Visio does ([d64cf3e](https://github.com/ChristopherVR/ooxml/commit/d64cf3e39ef41b10603d3f9c2cbf461c4ad859df))
- **visio:** Move shapes on lines that run slightly down or left ([2fa527e](https://github.com/ChristopherVR/ooxml/commit/2fa527e3ccbe759ca43cec110b475b37f02dc266))
- **visio:** Load the routing code for a line without its own ends ([fd76377](https://github.com/ChristopherVR/ooxml/commit/fd7637776bf2aa32dc6f889f89c622a2b1b5a0a3))
- **pdf:** Keep line ends and arrowheads in blurred shapes ([f41579b](https://github.com/ChristopherVR/ooxml/commit/f41579b2172e96539f72fc0ed943097682214025))
- **visio:** Shape glows of dashes and 3-D shapes as Visio does ([f4819de](https://github.com/ChristopherVR/ooxml/commit/f4819de8a476378152e7053a5008c4e762c93a53))
- **visio:** Keep the round dashes of an outline around a bevel ([8f51e66](https://github.com/ChristopherVR/ooxml/commit/8f51e66802a18e59c5ed1c2b9e5d703a26f47288))
- **visio:** Give each of many turned bevels its share ([3099781](https://github.com/ChristopherVR/ooxml/commit/3099781d4b13b40041765b61bbf4fefd1ee61387))
- **visio:** Light the walls of 3-D shapes in their material ([507c1ed](https://github.com/ChristopherVR/ooxml/commit/507c1edcb11450e9b3359d13bec97516a9891606))
- **visio:** Put the glow of a turned solid around its back ([75f0157](https://github.com/ChristopherVR/ooxml/commit/75f0157832d3afa5a970ff62ef28df3f60b3c684))
- **pdf:** Soften the edges of a shape with a bevel ([96601c0](https://github.com/ChristopherVR/ooxml/commit/96601c00a1b1113abe5167139925a604647add3f))
- **visio:** Save the formats of a part of a text as Visio reads them ([c3a9ea2](https://github.com/ChristopherVR/ooxml/commit/c3a9ea2a3b1b5be744f8e6cdc32116e5e0653779))
- **visio:** Follow handles, points and scratch cells in formulas ([d67457b](https://github.com/ChristopherVR/ooxml/commit/d67457bd85bf0db3a4fdb950ebfc21a904eacc28))
- **visio:** Read numbers in compared text in one pass ([5fb958d](https://github.com/ChristopherVR/ooxml/commit/5fb958d903ab6de53f5f23dbe70bb17aaf81e0fa))
- **visio:** Join numbers, units and colours to text as Visio does ([880675f](https://github.com/ChristopherVR/ooxml/commit/880675fc294014800ba4cf3931dd51c535d3d3d5))
- **visio:** Leave a data graphic made in Visio alone ([eae68ce](https://github.com/ChristopherVR/ooxml/commit/eae68ce5d5cd58f92af27978517ea2493f766ec0))
- **visio:** Read the markers of a master text once ([5e9d3fa](https://github.com/ChristopherVR/ooxml/commit/5e9d3fa1f216eed94d2659a28ea78cb55ef33768))
- **visio:** Make no slivers where outlines nearly touch ([1da80c8](https://github.com/ChristopherVR/ooxml/commit/1da80c8eb80661e24136318bb420258e34ced14b))
- **visio:** Take quadratic curves in the operations ([c9f1aaa](https://github.com/ChristopherVR/ooxml/commit/c9f1aaa3caf112d63b5fdc350a26f4ad30b6595d))
- **visio:** Pass the relaxed typecheck with edits without a page ([47f4448](https://github.com/ChristopherVR/ooxml/commit/47f44483c9f0761b609478b352e732052c9a933c))
- **pptx:** Make delete all ink follow locks, groups and rooms ([ae0653e](https://github.com/ChristopherVR/ooxml/commit/ae0653e25891e9db53fefb33ea86c95ee90d2830))
- **pptx:** Mark edited comments unread and sync read state across tabs ([a7a4e18](https://github.com/ChristopherVR/ooxml/commit/a7a4e18360ba150268938485749d97d9370c8c64))
- **pptx:** Write PowerPoint's own table cell gradient variations ([11ae347](https://github.com/ChristopherVR/ooxml/commit/11ae347df66ba1235d5bb4f893e254fa6ad3d935))
- **pptx:** Leave a table's outer edges under the Eraser, as PowerPoint ([40b4776](https://github.com/ChristopherVR/ooxml/commit/40b4776ee41b2967c1431e051091a45cc2e6e1cd))
- **pptx:** Draw converted SmartArt like PowerPoint and inside its box ([546d710](https://github.com/ChristopherVR/ooxml/commit/546d710b63a51b7ffe05020c10cc3a2088df0c8a))
- **pptx:** Keep the source handler when renaming a master or layout ([7a820d6](https://github.com/ChristopherVR/ooxml/commit/7a820d603538a556c987a28e3f1014c8eee8428d))
- **pptx:** Save a shared session while a picture has not arrived ([0ae4310](https://github.com/ChristopherVR/ooxml/commit/0ae43105be0ef5af6361eb521d4b76608a94f496))
- **visio:** Count the font of a bullet in the height of its line ([32c88ed](https://github.com/ChristopherVR/ooxml/commit/32c88ed4c84b6880a2bfa7449751741c7b0c95c2))
- **visio:** Count an Asian bullet of the user's own in its font ([bf5aca9](https://github.com/ChristopherVR/ooxml/commit/bf5aca97dbc8828a0af013d6d899dd4b3295bd63))
- **pptx:** Keep a diagram laid out again inside its frame ([9b6f45e](https://github.com/ChristopherVR/ooxml/commit/9b6f45ec3269988f23556e2daff20f43cd560590))
- **pptx:** Write a SmartArt backdrop's words once ([6c7e3cd](https://github.com/ChristopherVR/ooxml/commit/6c7e3cd7520cc5ea9331c651118754a5b7f05b84))
- **drawingml:** Read picture resolution the way PowerPoint does ([2611730](https://github.com/ChristopherVR/ooxml/commit/261173041173d2609db76b42fa511b4829998e81))
- **pptx:** Size tiles and replaced pictures by file resolution ([b09596a](https://github.com/ChristopherVR/ooxml/commit/b09596ae7a065bb92746d3ad47beacb3754420cb))
- **pptx:** Keep the transparency of table cell fills ([ca966e4](https://github.com/ChristopherVR/ooxml/commit/ca966e4474ac9a571ebd03ee3dceb6bf2b081682))
- **pptx:** Resolve the light collab entry from source ([3b2d4a6](https://github.com/ChristopherVR/ooxml/commit/3b2d4a6999eb9b1763f5b7b9786efb1fa8cf50cc))
- **pptx:** Write the slide author note with the change itself ([b84ad7b](https://github.com/ChristopherVR/ooxml/commit/b84ad7b3c24cf35507e1f1e57dc2121de646d918))

### Performance

- **visio:** Prove resizes of several groups in one pass ([4b808b7](https://github.com/ChristopherVR/ooxml/commit/4b808b77cfd4c7e898e2ff6223932be7f2c34f36))
- **visio:** Load the code that routes connectors with a connector ([08ce8b0](https://github.com/ChristopherVR/ooxml/commit/08ce8b0fd2d5e8a0b1dbac5a927ff99b8f11dad8))
- **visio:** Load the walk of a connector with the routing code ([f04e9b5](https://github.com/ChristopherVR/ooxml/commit/f04e9b5131416dad710d7e9b701e50d1d0bb0bef))
- **visio:** Load the order of turned groups on demand ([5f9af11](https://github.com/ChristopherVR/ooxml/commit/5f9af11cc912d1b7b5885636bb6f3a425b011237))
- **visio:** Work out the highlight of a material once ([809d333](https://github.com/ChristopherVR/ooxml/commit/809d3333f0ff74670c6f6f0bfcf6b66aea96d46d))
- **visio:** Load dialogs and rare edits when they are used ([43f2ec1](https://github.com/ChristopherVR/ooxml/commit/43f2ec1b8f776dd22fe557a774cb6b12e8759dca))
- **visio:** Format part of a long text without walking it again ([4b920d1](https://github.com/ChristopherVR/ooxml/commit/4b920d185a81f305c32b37cc4f53b8cb89e9db6b))
- **visio:** Load comment edits and three dialogs when they are used ([08888ca](https://github.com/ChristopherVR/ooxml/commit/08888cae671828fa7a615876bb470e629e07b0de))
- **email:** Read RTF messages without the bitmap decoder ([b565736](https://github.com/ChristopherVR/ooxml/commit/b565736936332290ed17e527ef64a105b9ad2d33))
- **visio:** Load layer property and hyperlink edits on first use ([67c1a42](https://github.com/ChristopherVR/ooxml/commit/67c1a42d5bf423981b5850c23cc32fe3f8d85aa7))
- **drawingml:** Keep the fill textures out of the shared entry ([a370df6](https://github.com/ChristopherVR/ooxml/commit/a370df655e256ba39e990d856f55e7b0ebc69d42))

### Documentation

- Sync translations with English and fix broken references ([7c92b48](https://github.com/ChristopherVR/ooxml/commit/7c92b486fe359a7297247c84321911de89ddcd10))

### Testing

- **visio:** Check the turned shadow of a text in the PDF as well ([f501abe](https://github.com/ChristopherVR/ooxml/commit/f501abea2f7649978ce80d842eae47e40dc24b93))
- **pptx:** Wait for embedded files before saving a shared deck ([a3373bd](https://github.com/ChristopherVR/ooxml/commit/a3373bd2b901952394aab3b99c80efddbe90aed0))
- **visio:** Check line cuts, material 9 and lapping triangles ([0a1594a](https://github.com/ChristopherVR/ooxml/commit/0a1594ae7a7c999d528db8fe5c51c34b914d2003))
- **visio:** List the new behavior exports ([f18617e](https://github.com/ChristopherVR/ooxml/commit/f18617ecc7f6cc21e79470e504781e302d2906d6))
- **pptx:** Compare link targets exactly ([e520fe1](https://github.com/ChristopherVR/ooxml/commit/e520fe1c5e4379f1f608bb33bb34c7a116f3c91c))
- **pptx:** Format the crop export expectations ([c7f6387](https://github.com/ChristopherVR/ooxml/commit/c7f6387353a8915cabd3bdaeaff739870ed054bb))

## [3.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.7.0) - 2026-12-28

### Features

- **visio:** Edit drawings of up to about 12,000 shapes ([f8f64b1](https://github.com/ChristopherVR/ooxml/commit/f8f64b1300dce2dca5b913cf96f523e2dff73e58))
- **visio:** Draw every kind of shadow as Visio does ([d060765](https://github.com/ChristopherVR/ooxml/commit/d0607657db9a0247acba504a8c694109da63c466))
- **visio:** Draw line gradients of every direction as Visio does ([39693e9](https://github.com/ChristopherVR/ooxml/commit/39693e98425000a779a46a706e481617d8161355))
- **visio:** Draw compound lines, dashes and ends as Visio does ([d29674a](https://github.com/ChristopherVR/ooxml/commit/d29674ad8f19d04498dd51f5e7a00bc7e09c269b))
- **visio:** Draw text lines and mixed directions as Visio 16 ([af8464f](https://github.com/ChristopherVR/ooxml/commit/af8464f20c4b77020b7c4b76bfa2e4af11aba01c))
- **visio:** Draw vertical text as Visio 16 ([7f3aedf](https://github.com/ChristopherVR/ooxml/commit/7f3aedf28f15f2a4447a3eec446d378d2b952386))
- **visio:** Measure 56 more Windows and Office fonts as Visio 16 ([951051e](https://github.com/ChristopherVR/ooxml/commit/951051efc9a2766a2652565d06cb6541beb331da))
- **visio:** Change the color of a layer in layer properties ([90a009d](https://github.com/ChristopherVR/ooxml/commit/90a009df01f1bcbd2ff2c19b2211b0b77776f5cb))
- **visio:** Add a format picture dialog and crop metafiles ([96ff510](https://github.com/ChristopherVR/ooxml/commit/96ff5109c3f13c2f489b5755b89185dd7660b9ed))
- **visio:** Write moves, sizes and flips into formulas as Visio does ([b602486](https://github.com/ChristopherVR/ooxml/commit/b6024864b68ba87be0cb0745c6b0ce3abebdc92c))
- **visio:** Write formats and page settings into bound formulas ([1488d83](https://github.com/ChristopherVR/ooxml/commit/1488d835b3238888c7823e8d4a223811a55f3710))
- **visio:** Group and ungroup shapes whatever connectors hold ([031b4a3](https://github.com/ChristopherVR/ooxml/commit/031b4a3341fd296e725bff8bf53380cb4bd4d89a))
- **visio:** Delete stencil and connected shapes among other edits ([11296ea](https://github.com/ChristopherVR/ooxml/commit/11296ea86862315f565d9b193718fd30752790a6))

### Bug Fixes

- **visio:** Show stored bitmaps as Visio does ([c2720d1](https://github.com/ChristopherVR/ooxml/commit/c2720d17b4995a266a53a39c80440a7a5b6f05e5))
- **visio:** Draw metafiles with text, bitmaps and EMF+ ([5d375aa](https://github.com/ChristopherVR/ooxml/commit/5d375aa0c34b84cb3c1ab0d5793a38e6814f659a))
- **visio:** Leave metafile pictures opaque and unadjusted ([a69beee](https://github.com/ChristopherVR/ooxml/commit/a69beee349c5dff628187920c55a695d236db08a))
- **visio:** Keep a slow metafile from blocking its drawing ([33b2698](https://github.com/ChristopherVR/ooxml/commit/33b26983dfb29fbc663a52a8f7d5ea46bc869404))
- **visio:** Do not count metafiles as decoded pixels ([598527c](https://github.com/ChristopherVR/ooxml/commit/598527c8c76fd0681708c155b316e88e0387739f))
- **visio:** Read bitmap opacity for every header version ([eff9124](https://github.com/ChristopherVR/ooxml/commit/eff91245f40a75c56b2487a4780976d9ccf0d21c))
- **visio:** Insert a metafile at the size it was made for ([20296ac](https://github.com/ChristopherVR/ooxml/commit/20296acaee709fb1b5427510649b22908a1d4c94))
- **visio:** Draw metafiles by their real cost and count their pixels ([98087fe](https://github.com/ChristopherVR/ooxml/commit/98087fec06b28c0c4c87f8e5e4bc4b6be50e6b0d))
- **visio:** Try every metafile briefly before the slow ones ([a19468d](https://github.com/ChristopherVR/ooxml/commit/a19468da386fc2379d7c035504cc874dee070979))
- **visio:** Show the new picture of a master and pay for photos once ([926393f](https://github.com/ChristopherVR/ooxml/commit/926393f3c4b8701ae85e98ba10d00123e4394627))
- **visio:** Look for a chart in an embedded workbook once ([57493a1](https://github.com/ChristopherVR/ooxml/commit/57493a1b4453c9e12c2ca0185e04bc45769d92ba))
- **pdf:** Repeat the gradients that repeat in a drawing ([86d7fe4](https://github.com/ChristopherVR/ooxml/commit/86d7fe49b247410842a82f66dc58ec46ad475684))
- **visio:** Open the large drawings Visio saves ([8fa9626](https://github.com/ChristopherVR/ooxml/commit/8fa96260222921b5253f5cf286f1d247a2ffbc68))
- **visio:** Open drawings with long texts in shape data ([57aa661](https://github.com/ChristopherVR/ooxml/commit/57aa66172241b74548403bcb2841701c811b7450))
- **visio:** Count an svg picture in every place it is painted ([edd83eb](https://github.com/ChristopherVR/ooxml/commit/edd83eb192c6055e11966041509f409387747efd))
- **visio:** Let the other limits follow the number of shapes ([0fd691f](https://github.com/ChristopherVR/ooxml/commit/0fd691fa1786ca12eb1273df19ef412306fb965f))
- **visio:** Keep a text too long to write when its row is edited ([574f1c8](https://github.com/ChristopherVR/ooxml/commit/574f1c86af3a045f72c4a49654c59fbeabd82ba5))
- **visio:** Give the parsing worker the heap limit of its page ([4d54725](https://github.com/ChristopherVR/ooxml/commit/4d547254ad66479e7746061403934acc52dff4b7))
- **visio:** Read up to a million geometry rows of a drawing ([e8e34e4](https://github.com/ChristopherVR/ooxml/commit/e8e34e49a4b9857b2ee42e08813053c37874f725))
- **visio:** Keep the masters of a drawing between reads of its pages ([02342c9](https://github.com/ChristopherVR/ooxml/commit/02342c9d2470a8f8ec9682a9b4847c3e68de4854))
- **pdf:** Repeat the gradient of a wide outline to its edge ([0592a80](https://github.com/ChristopherVR/ooxml/commit/0592a8029fdd10813ab8e153e08be3390d806c53))
- **visio:** Leave a slow computer time for the drawing itself ([aceb757](https://github.com/ChristopherVR/ooxml/commit/aceb757289f9a4241863c1dedc686b594dd68e0e))
- **core:** Name the default member of CreateUnoStruct ([f909d8b](https://github.com/ChristopherVR/ooxml/commit/f909d8b0d05d8812bec1b6f4e1acdf58c64e33f2))
- **visio:** Charge the formulas of an edit to its memory ([26e1754](https://github.com/ChristopherVR/ooxml/commit/26e1754fb29a29fc470fac4ded215c44d486ff38))
- **visio:** Finish edits of a large page with one copy of it ([b5bec54](https://github.com/ChristopherVR/ooxml/commit/b5bec548d4315500ce6e1b5b3157ff7335ea3f65))
- **visio:** Move and resize among many instances of a large master ([af7dab7](https://github.com/ChristopherVR/ooxml/commit/af7dab7dbb3e875e938fe6560050b2b239b8a18a))
- **visio:** Save the same bytes from a part edited in place ([b1851d3](https://github.com/ChristopherVR/ooxml/commit/b1851d3f4d880e9ddf108a67762b11eb02dec602))
- **visio:** Give edits on slow computers more time and keep typed text ([d4828cc](https://github.com/ChristopherVR/ooxml/commit/d4828ccf6e4ab05cc2f14b470bb9c4fbf45d5ae6))
- **visio:** Never follow fewer cells for a larger edit budget ([85056c0](https://github.com/ChristopherVR/ooxml/commit/85056c0d7c83aea3956eecf35ac8e222a8e33d65))
- **visio:** Keep the memory of editing a large page to about 3 GB ([794b839](https://github.com/ChristopherVR/ooxml/commit/794b83983acf70e181c18feef2ee1f975a82df83))
- **visio:** Draw a metafile inside a metafile ([2332199](https://github.com/ChristopherVR/ooxml/commit/2332199688663af73d3d884528d1825dcdeaa00e))
- **visio:** Resize several text-sized shapes with a glued connector ([8fbd3f3](https://github.com/ChristopherVR/ooxml/commit/8fbd3f385d0477fcc97fd89cade0eb9a4772b370))
- **deps:** Update emf-converter to 5.1.3 ([99fca1c](https://github.com/ChristopherVR/ooxml/commit/99fca1c695cd2a9bbf740a118553e3002270a1aa))
- **visio:** Put the own style of an instance before its master ([e8aa9fc](https://github.com/ChristopherVR/ooxml/commit/e8aa9fc861266eb7123584e436b888685935969d))
- **visio:** Edit instances by their own style, as they are drawn ([6d2865c](https://github.com/ChristopherVR/ooxml/commit/6d2865c91aabca07a793f7eaa2f84eb22f4d3fe4))
- **visio:** Paint the classic gradients as Visio's page has them ([fda3c52](https://github.com/ChristopherVR/ooxml/commit/fda3c52b91b41524eb6b195502828fe6fbd53583))
- **visio:** Span line gradients over the area Visio gives them ([fd2ba1d](https://github.com/ChristopherVR/ooxml/commit/fd2ba1df3b52fe7241c6ab53ff24a3c29785ce58))
- **visio:** Lay out lines with many repeated rows in linear time ([cab6cad](https://github.com/ChristopherVR/ooxml/commit/cab6cad026065b1759fb04b2c0e3ef9ac522c273))
- **visio:** Give a shadow preset the size of the shape ([f209ebc](https://github.com/ChristopherVR/ooxml/commit/f209ebc045c9afba5abcc4a4e837e2d18001703d))
- **visio:** Mirror line gradients past the outline beside a fill ([6a57a5a](https://github.com/ChristopherVR/ooxml/commit/6a57a5a4c2828772c329415fabaddcf2ff09de99))
- **visio:** Paint arrowheads with the gradient of their line ([3f9d19e](https://github.com/ChristopherVR/ooxml/commit/3f9d19ee65a4a096d9af5d4d8791a84ea0f134d5))
- **visio:** Count compound lines by what they take in an export ([c9589e4](https://github.com/ChristopherVR/ooxml/commit/c9589e4d386675d7ad34645889a18b806220a1d3))
- **visio:** Start initial capitals where Visio 16 starts a word ([75940a2](https://github.com/ChristopherVR/ooxml/commit/75940a20e47253e7cad6cb993472759c23dd22df))
- **visio:** Draw old and missing font names in Calibri as Visio 16 ([334148b](https://github.com/ChristopherVR/ooxml/commit/334148bfe7036af218273bf60658ed02cb507f12))
- **visio:** Draw one straight overline beside mixed vertical letters ([3d6e41e](https://github.com/ChristopherVR/ooxml/commit/3d6e41e46aa9c5af80f5a1377a3ebde50e347373))
- **visio:** End straight connectors on what a shape or group draws ([ba9ac5c](https://github.com/ChristopherVR/ooxml/commit/ba9ac5ca03d2a3313a364048dded56008b9bae96))
- **visio:** Bound the work of a value passed on by SETATREF ([904e87b](https://github.com/ChristopherVR/ooxml/commit/904e87b0e19d20d28b4e4beafdedb92d241d01e4))
- **visio:** Format a shape with SETATREF beside its own copies ([6c4e808](https://github.com/ChristopherVR/ooxml/commit/6c4e80879f4618a6d3994bd30504575597dd6517))
- **visio:** Leave one value where two settings go to the same cell ([aeb5702](https://github.com/ChristopherVR/ooxml/commit/aeb5702b7bea3c9c63eba487eebbd96b3c1ac5ca))
- **visio:** Place the pin of a corner resize as Visio does at a limit ([5118454](https://github.com/ChristopherVR/ooxml/commit/51184547363ee99925ec263dfcf9536adb446dba))
- **visio:** Delete a group while a stencil connector is glued into it ([d551588](https://github.com/ChristopherVR/ooxml/commit/d55158856cc7023e202c4a48fd79c054c35a06d8))
- **visio:** Crop a flipped picture without moving it ([7f571cd](https://github.com/ChristopherVR/ooxml/commit/7f571cdc286f98788d6395595796c683a9f2a4fa))
- **visio:** End connectors on outlines by the own style of a shape ([340ed83](https://github.com/ChristopherVR/ooxml/commit/340ed83fadce5d70247d98e8694cb194cafbbdf7))

### Performance

- **visio:** Load the metafile drawing code on demand ([0bab60b](https://github.com/ChristopherVR/ooxml/commit/0bab60b506221904752190f847e812eddff8ce85))
- **visio:** Fetch the metafile reader only for drawings that have one ([5e0cafe](https://github.com/ChristopherVR/ooxml/commit/5e0cafedece29dc1e1755958504a65096d3a6bd2))
- **visio:** Keep ribbon updates off the shapes of a large page ([9290e77](https://github.com/ChristopherVR/ooxml/commit/9290e77fbf569210ddc017c129ddf16b7b0c7ded))
- **xml:** Keep a helper of visio's edits out of the xml entry ([ef4fcd9](https://github.com/ChristopherVR/ooxml/commit/ef4fcd94d4c493c64569b94530d339638ac12314))
- **visio:** Load the edits of external data and page removal on demand ([1312c55](https://github.com/ChristopherVR/ooxml/commit/1312c5559994f141377e06a6c6864f2857a2a333))
- **visio:** Share the soft shadows of shapes that repeat in a PDF ([d4a4f7b](https://github.com/ChristopherVR/ooxml/commit/d4a4f7b6edeccde5ebaa7b258602f5450d38345d))
- **visio:** Load the outlines for straight connectors on demand ([524469e](https://github.com/ChristopherVR/ooxml/commit/524469ed6025bc27e8e8d8627d6aac6d307f0152))
- **visio:** Load layer, data graphic and org chart import code later ([b6b349d](https://github.com/ChristopherVR/ooxml/commit/b6b349d7cc69522f79544a48309e0f357eb9f6a0))

### Refactor

- **visio:** Read metafile pictures without a tag regexp ([df4a772](https://github.com/ChristopherVR/ooxml/commit/df4a7728f6ff4cade24be761c49e113b468c3f37))

### Documentation

- **visio:** Describe metafile pictures and their limits ([9b88aab](https://github.com/ChristopherVR/ooxml/commit/9b88aab3b49ca9ba50efc3d14b3efaa5bed89ca7))
- **visio:** State what nine seconds of pictures draw when measured ([eb2fc18](https://github.com/ChristopherVR/ooxml/commit/eb2fc180bc0066e07d164158846e257e89e7335e))
- **visio:** State what large drawings do and where they stop ([c283820](https://github.com/ChristopherVR/ooxml/commit/c283820d5fa6f6025231444cc9bea0ebb74754cb))
- **visio:** Say what vertical text and letter lines leave out ([2a26fc7](https://github.com/ChristopherVR/ooxml/commit/2a26fc7cd6754eef022c1d91f8488550918434ad))

### Testing

- **visio:** Write the PNG header of a metafile test as text ([7799baf](https://github.com/ChristopherVR/ooxml/commit/7799bafbe19bdee8fa72eeaa4bb17b67da65ef02))
- **visio:** Keep the outline of the gradient reach case past the limit ([e8b504a](https://github.com/ChristopherVR/ooxml/commit/e8b504a3d9642102bf1a14eadce9baded9188011))
- **visio:** Check Arabic digits in a row and marks in vertical text ([88dbd87](https://github.com/ChristopherVR/ooxml/commit/88dbd87ab217d4f4a90b85985927404a3f006454))
- **visio:** Name the picture corners in the crop test ([b0d1804](https://github.com/ChristopherVR/ooxml/commit/b0d18049fe419c3e26ba68fc236439c3c11dd53a))
- **visio:** Give the picture corners of the crop test a type ([2829680](https://github.com/ChristopherVR/ooxml/commit/28296802270ed338221a8ec872cfcc0360f0fcde))
- **visio:** Expect the recorded pin of a corner resize at a limit ([9cbba4c](https://github.com/ChristopherVR/ooxml/commit/9cbba4c74850baafa7f204bdc10217fffd2f8810))
- **visio:** Give the group resizes of a recording more time ([d20a9f5](https://github.com/ChristopherVR/ooxml/commit/d20a9f52e60e574f061879cead557bd38ffd515c))

### Dependencies

- **deps:** Bump emf-converter to 5.1.1 ([5f7daea](https://github.com/ChristopherVR/ooxml/commit/5f7daeaf3b14d01bb40508d64a526c3daf5fe8bc))
- **deps:** Bump emf-converter to 5.1.2 ([a3c66d6](https://github.com/ChristopherVR/ooxml/commit/a3c66d6500243a2a2ebabeab91eec3c29c2109ce))
- **deps:** Bump the production-minor-and-patch group across 1 directory with 30 updates ([fdb09d8](https://github.com/ChristopherVR/ooxml/commit/fdb09d848ae0ec1172d8484e659025d318e662db))
- **deps:** Merge the production group of 30 updates ([9363c46](https://github.com/ChristopherVR/ooxml/commit/9363c465279b22f689772e85de10b35a46c87a9e))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 12 updates ([ede6931](https://github.com/ChristopherVR/ooxml/commit/ede693104000dc0c499566b7c4b0d9ff1cf4229d))
- **deps-dev:** Merge the development group of 12 updates ([b549565](https://github.com/ChristopherVR/ooxml/commit/b549565be12357552c92f4683cf4dda104124b3a))

## [3.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.6.0) - 2026-12-28

### Features

- **pdf:** Decode CFF glyph outlines and embed OpenType fonts across exports ([7709651](https://github.com/ChristopherVR/ooxml/commit/7709651a7ff3ea615e684ace6ba9e0d54319865f))
- **vba:** Wire paused debugger inspector for variables, assign and live evaluate ([3ef87a7](https://github.com/ChristopherVR/ooxml/commit/3ef87a7fed03c8a1a91f5df0776aee0a8faa3095))
- **pptx:** Parse and honour override and xfrmType in animation playback ([15737bd](https://github.com/ChristopherVR/ooxml/commit/15737bd7f3ad0c4e7f05c9cf8ee3cad5955964c5))
- **visio:** Scale free-end lines proportionally when resizing groups ([450b683](https://github.com/ChristopherVR/ooxml/commit/450b6836518fa7c291e431ec546df4e4ae6ee2b5))
- **visio:** Allow grouping collinear lines with zero-height or zero-width boxes ([dac09f7](https://github.com/ChristopherVR/ooxml/commit/dac09f762fffc2f0f8b54ea02f7c4a85552bad59))
- **visio:** Graduate Visio from Beta to Stable ([6ba0828](https://github.com/ChristopherVR/ooxml/commit/6ba082849b6ea31ac9019df88741de2ec2394f6c))
- **visio:** Allow grouping connectors glued to outer shapes ([514d5e8](https://github.com/ChristopherVR/ooxml/commit/514d5e82ee504999a54ac8925672c7e8b619cc3b))
- **docx:** Convert notes with SmartArt and newly added drawings ([a9dbbfa](https://github.com/ChristopherVR/ooxml/commit/a9dbbfae150a17e92e2983fe905bccc7fa67a004))
- **pptx:** Support coherent3DOff set/clear and video retargeting ([e6cb485](https://github.com/ChristopherVR/ooxml/commit/e6cb4852cc2f81e8e6204044f88c1d820cad964e))
- **pptx:** Allow editing p:bldDgm, a:extraClrSchemeLst, and layout a:themeOverride ([f7abaab](https://github.com/ChristopherVR/ooxml/commit/f7abaabbfdf866f0a015fd959eecd8d6fd1fe8a9))
- **pptx:** Add typed read/edit/remove model for p:smartTags recognizer parts ([bca92b4](https://github.com/ChristopherVR/ooxml/commit/bca92b48db91eeb9a8865500ff4e171718c8a290))
- **docx:** Give overridden right-to-left text ActualText in the PDF ([836458d](https://github.com/ChristopherVR/ooxml/commit/836458d677594af08987cbcc1e3721b66a52b92d))
- **visio:** Keep the formats of stencil text while it is retyped ([8cf577f](https://github.com/ChristopherVR/ooxml/commit/8cf577f1f31b064cbfca9704f00208e93c5eca54))
- **visio:** Keep region gradients and picture-page text in PDFs ([5c1d1ec](https://github.com/ChristopherVR/ooxml/commit/5c1d1ec99e403e1029e0ecd6ad1a9ab9ee9a4579))
- **visio:** Format cells and page sizes whose formulas read others ([39bc115](https://github.com/ChristopherVR/ooxml/commit/39bc115b64a0c58ca23da3430e55a5cce6423644))
- **chart:** Draw the authored turn of titles and tick labels ([bfb0525](https://github.com/ChristopherVR/ooxml/commit/bfb05251edc47fcc9494f871039a8e7649ed5b79))
- **pptx:** Turn chart titles and tick labels as authored ([4c977d3](https://github.com/ChristopherVR/ooxml/commit/4c977d3a72191fef995e22222621f563d65ab5b1))
- **diagram:** Keep SmartArt connector lines in PowerPoint and caches ([fddfb35](https://github.com/ChristopherVR/ooxml/commit/fddfb35e2b5ec2dd1cbc0fb25cdcd44e57cb6b00))
- **ui:** Offer theme colors in graphics fill and keep them ([a55918e](https://github.com/ChristopherVR/ooxml/commit/a55918e41a79fc0ca769a1e3d81a5240aa7c25cb))
- **xlsx:** Edit PivotTables with formats and error texts ([90bd800](https://github.com/ChristopherVR/ooxml/commit/90bd8000920f497419120f2864965020c47c3e7e))
- **xlsx:** Print right-to-left worksheets from the right edge ([86dd0d4](https://github.com/ChristopherVR/ooxml/commit/86dd0d4119917501856208a80a534ef4445741da))
- **pptx:** Apply picture fills, bevels and sizes to a selection ([937848f](https://github.com/ChristopherVR/ooxml/commit/937848fa7202fcfe29426f721bfc046793777b30))
- **pptx:** Reuse slides with table styles, comments and fonts ([78153cf](https://github.com/ChristopherVR/ooxml/commit/78153cfb724b08de73c87469f0e2a697887bdb83))
- **pptx:** Paste table styles and let the newer copy win ([286c8e4](https://github.com/ChristopherVR/ooxml/commit/286c8e40b1e4f99ce42b5e2b8df9611d3d574432))
- **pptx:** Copy elements between browser windows ([f90b47c](https://github.com/ChristopherVR/ooxml/commit/f90b47c059ebeadc0fcad75399d32d081e8f3c0c))
- **visio:** Store inserted svg pictures as a png visio shows ([2b36bd1](https://github.com/ChristopherVR/ooxml/commit/2b36bd11fa8e5ab48ea87692d776145189c3925b))
- **visio:** Draw the wmf and richer emf previews of embedded objects ([8b0afcc](https://github.com/ChristopherVR/ooxml/commit/8b0afccb58925757bdc68153e95bdf90a1faa6cd))
- **visio:** Group the lines of a stencil with other shapes ([57a7e7c](https://github.com/ChristopherVR/ooxml/commit/57a7e7ce9597ed6200918093bd1995115582b4da))
- **visio:** Ungroup turned groups that hold right-angle connectors ([4bdb9ae](https://github.com/ChristopherVR/ooxml/commit/4bdb9aec8dda66b76d70220014185946df13eb20))
- **xlsx:** Paint right-to-left sheets from the right ([1e01aec](https://github.com/ChristopherVR/ooxml/commit/1e01aecb09447a90b720ba4a2bf30c2240b2b339))
- **xlsx:** Preview and print right-to-left sheets from the right ([41b84c4](https://github.com/ChristopherVR/ooxml/commit/41b84c485719ab90bb66f38a5823bdd07d8d7926))
- **xlsx:** Add page layout, sheet right-to-left ([d84f1ac](https://github.com/ChristopherVR/ooxml/commit/d84f1acc93618a16c53900cd4688803b0ab7bd34))
- **xlsx:** Read and align cell text by its reading order ([b6af675](https://github.com/ChristopherVR/ooxml/commit/b6af6758e035bcc8aaa9d4017889fb5ba6376453))
- **xlsx:** Keep the text direction of cells in ods and copied html ([198fd2c](https://github.com/ChristopherVR/ooxml/commit/198fd2c4a3c5a0f03377dca58c8632b7f5116173))
- **ui:** Let a host block macros in files from the internet ([ab5b926](https://github.com/ChristopherVR/ooxml/commit/ab5b926bd617a62ee83f2b72fcccfdc27103e4dd))
- **xlsx:** Find the linked workbook a button's macro is in ([c98b2fa](https://github.com/ChristopherVR/ooxml/commit/c98b2faccc81c8ab1af54cbc6028953b9908f14c))
- **automation:** Run a macro of one workbook for another ([328e8d6](https://github.com/ChristopherVR/ooxml/commit/328e8d63662b78d4be62b69b0bbec40e0547315e))
- **xlsx:** Run macros that are in a linked workbook ([fd31300](https://github.com/ChristopherVR/ooxml/commit/fd31300bdfa9dfc377b9e2aa04b68e83ab5e3615))
- **automation:** Route control events to document modules ([bfb6067](https://github.com/ChristopherVR/ooxml/commit/bfb60672a7e49b00a871a69bc149c1a4c717810d))
- **pptx:** Add comment read-state contracts and strings ([2d845db](https://github.com/ChristopherVR/ooxml/commit/2d845db17f92b48be2ea649bbb8527dd005bc381))
- **pptx:** Add delete all ink for a slide or the whole deck ([a669310](https://github.com/ChristopherVR/ooxml/commit/a66931077f9bfa3aae82ef2115fc9d5759c32a51))
- **docx:** Count LISTNUM fields with a named list template ([b5bfdb8](https://github.com/ChristopherVR/ooxml/commit/b5bfdb8bc1a846bb245ab3a40be2dbadc6c917e5))
- **docx:** List nested bookmarks and go to table columns ([1c22618](https://github.com/ChristopherVR/ooxml/commit/1c22618d03874fb2be7bde3599a0846cadc69591))
- **pptx:** Let live versions arrive during a slide show ([09940a3](https://github.com/ChristopherVR/ooxml/commit/09940a30d6f6a3867ea124b1e17fad1c522c142a))
- **pptx:** Suggest designs for a slide from its own content ([32de281](https://github.com/ChristopherVR/ooxml/commit/32de281929f1c430e4ef3cc187114ab5285ada12))
- **speech:** Measure a rehearsal from sound and spoken words ([98c8f6c](https://github.com/ChristopherVR/ooxml/commit/98c8f6c327fdb5748a4fda70d838b4b156761cb2))
- **pptx:** Add contracts and strings for Designer and the coach ([3204304](https://github.com/ChristopherVR/ooxml/commit/3204304586f9fd770b927628586d2b4ebf53d5b2))
- **vba:** Run what excel's macro recorder writes ([34dfbc9](https://github.com/ChristopherVR/ooxml/commit/34dfbc9b0215b4e47c62dd44e17ef551c2ff34f3))
- **xlsx:** Let recorded macros and new events run in the editor ([0232452](https://github.com/ChristopherVR/ooxml/commit/0232452ee0b87bec0498c43d47e40c70e24605bc))
- **docx:** Merge what two people write in one note or header ([e338f10](https://github.com/ChristopherVR/ooxml/commit/e338f106e035ff029934a53815d23fb68432bc47))
- **docx:** Add and delete columns while others edit the table ([f0833fb](https://github.com/ChristopherVR/ooxml/commit/f0833fb38f605624c3d64c1e658a4f531921e946))
- **docx:** Mention people in comments ([4ad2274](https://github.com/ChristopherVR/ooxml/commit/4ad2274a7fa18b7736f3a0045d372a25061da9a5))
- **docx:** Lay out and edit the spacing between table cells ([a7642f2](https://github.com/ChristopherVR/ooxml/commit/a7642f20a01329435cec28532615b7f7ffac6e93))
- **docx:** Size AutoFit columns for merged widths and gaps as Word ([a9ebee8](https://github.com/ChristopherVR/ooxml/commit/a9ebee84c509fca09a448b2425836486d47a75e9))
- **pptx:** Add the Designer pane and its host options ([441431a](https://github.com/ChristopherVR/ooxml/commit/441431a7797063ab3a845c847d6f64a50900b1af))
- **drawingml:** Extract solid a:fill and verify clrChange/alpha ops in effect-dag ([4f6da73](https://github.com/ChristopherVR/ooxml/commit/4f6da733eae7b28707391e37389c40359bc405f7))
- **pptx:** Rehearse a slide show with a coach ([c2309be](https://github.com/ChristopherVR/ooxml/commit/c2309beed0297a6ccd2a5cfd53d1e5bdfb771607))
- **proofing:** Check text with a host's services while it is typed ([8aef310](https://github.com/ChristopherVR/ooxml/commit/8aef310777d46790ae06b8494c7445980762e2a7))
- **docx:** Mark a host's spelling and grammar findings while typing ([f49f063](https://github.com/ChristopherVR/ooxml/commit/f49f063a1a43d762e70069879acd6df9a2203890))
- **pptx:** Mark a host's findings in the text box being edited ([b3f8a45](https://github.com/ChristopherVR/ooxml/commit/b3f8a459e7e51433a89f3769ed7ecbb48922f21e))
- **pptx:** Draw vertical and stacked text in SVG and PDF exports ([d82da7f](https://github.com/ChristopherVR/ooxml/commit/d82da7f09ae71c5d926fe67836ad7ca2f1f6c1b0))
- **pdf:** Draw stretched and skewed shadows of drawings ([e99ec49](https://github.com/ChristopherVR/ooxml/commit/e99ec4913d8fbe9a265f71f54f446b6716837dad))
- **pptx:** Read smartart effects and the place of chart shadows ([2babee3](https://github.com/ChristopherVR/ooxml/commit/2babee3d306915fd4a88e3a5c0f627a9573dd380))
- **pptx:** Export effects of groups, tables, charts and smartart ([6a2eb81](https://github.com/ChristopherVR/ooxml/commit/6a2eb8128638bdb6fc011693a8c6a2f6f6d1be1c))
- **pptx:** Note chart effects that no pane or export shows ([4519142](https://github.com/ChristopherVR/ooxml/commit/4519142c08eba05b37c222245f878857eb89a2d6))
- **visio:** Draw custom line patterns, fill patterns and line ends ([0699d19](https://github.com/ChristopherVR/ooxml/commit/0699d195b8280ae2cb6ea8967e351549f5ecb5b3))
- **pptx:** Record a narration for each slide while the show runs ([59ce406](https://github.com/ChristopherVR/ooxml/commit/59ce4069c207720aa4ae49f964d3b575c11f17bc))
- **pptx:** Record the camera into the frame of a cameo ([58d9553](https://github.com/ChristopherVR/ooxml/commit/58d955382a8081894825f7b38f4e134388f6e010))
- **docx:** Move column borders and row heights as word does ([770da65](https://github.com/ChristopherVR/ooxml/commit/770da653575eb8896e13a86ef4bcec470a5bc2de))
- **docx:** Lay out right-to-left tables as word does ([f083c8c](https://github.com/ChristopherVR/ooxml/commit/f083c8c2d7f613f3a080cee206a786005b7180df))
- **docx:** Read the formatting of tables in clipboard html ([11150b3](https://github.com/ChristopherVR/ooxml/commit/11150b35bab45a943d3a057538738c1448226460))
- **docx:** Move and size floating pictures in open headers ([6f6bb46](https://github.com/ChristopherVR/ooxml/commit/6f6bb46377f4bb5d3a689c38a61654306073fcea))
- **docx:** Edit the wrap points of pictures and shapes ([dc07b1d](https://github.com/ChristopherVR/ooxml/commit/dc07b1d57f9f3ec632dbdfa18ee8980ea8d1ee93))
- **xlsx:** Edit wordart that was made in excel ([dc5e5b6](https://github.com/ChristopherVR/ooxml/commit/dc5e5b6a071898555bc998d547edda29c0777324))
- **docx:** Edit wordart that was made in word ([c3f2081](https://github.com/ChristopherVR/ooxml/commit/c3f20815984aa5f434015d66c9dedd4676299075))
- **docx:** Edit wordart in an open header, and note lost reflections ([55cc99c](https://github.com/ChristopherVR/ooxml/commit/55cc99c3460e8aa8b586ac62d09f88ebde7e3449))
- **pptx:** Write hebrew and arabic in pdfs in the order shown ([7e560f8](https://github.com/ChristopherVR/ooxml/commit/7e560f8a295f0b272799aaa58e8491cb9242076f))
- **visio:** Apply the print flags to print, pdf and png ([bde7d40](https://github.com/ChristopherVR/ooxml/commit/bde7d4071238cd106df1829860e42ee8eb3737dd))
- **visio:** Edit a hidden group that still shows a member ([944ec98](https://github.com/ChristopherVR/ooxml/commit/944ec98d2c11b84f095016bb7bf249495b209b5a))
- **pptx:** Repeat tiled pictures and picture fills in pdfs ([38fca76](https://github.com/ChristopherVR/ooxml/commit/38fca7609ba2da31f1e668fc33dd2c5c3cd1ae14))
- **docx:** Paste notes, shapes and charts between browser tabs ([a16aae2](https://github.com/ChristopherVR/ooxml/commit/a16aae2e0497a62ff50b594dcce2b52d625168f3))
- **visio:** Lay out lines that mix fonts by each font's numbers ([a934171](https://github.com/ChristopherVR/ooxml/commit/a93417177ed929a7bf7b94e0ca4879abf26d4265))
- **opc:** Create Office objects and draw what they show ([3fb642c](https://github.com/ChristopherVR/ooxml/commit/3fb642c707cc4369193b47cff6c2bbfed968538c))
- **docx:** Store an edited embedded object with its new picture ([caa5401](https://github.com/ChristopherVR/ooxml/commit/caa54014a50f9697733bae83f4dc3965d1a57186))
- **xlsx:** Replace the file of an embedded object as one edit ([66ad30f](https://github.com/ChristopherVR/ooxml/commit/66ad30f5b3d3eb4ce48c1b78ec39af2912cb3e64))
- **xlsx:** Share shapes, text boxes and groups in a workbook ([3e94903](https://github.com/ChristopherVR/ooxml/commit/3e949034c532fdc495b41023f833a3eab94a941d))
- **ui:** Group pictures and charts in a shared workbook ([639129b](https://github.com/ChristopherVR/ooxml/commit/639129be74a287b1f3eac2c1a4e8d02c61c95613))
- **xlsx:** Share smartart and form controls in a live session ([693f957](https://github.com/ChristopherVR/ooxml/commit/693f957303f6eeb4927d57ece86bc4ea272d1600))
- **xlsx:** Share theme, cell styles, backgrounds and custom views ([e29fe0e](https://github.com/ChristopherVR/ooxml/commit/e29fe0eabd87eb2583672f07dae0e906def32cbf))
- **pptx:** Send a room the original parts somebody lacks ([3939799](https://github.com/ChristopherVR/ooxml/commit/39397990b02ab8b1e41d295433e5db4b6870883c))
- **pptx:** Save a shared deck complete without its file ([1438078](https://github.com/ChristopherVR/ooxml/commit/1438078f4ff37b372d04d4570f85ab2dab521b4f))
- **visio:** Show the blur, sharpening and denoising of a picture ([ffe3adc](https://github.com/ChristopherVR/ooxml/commit/ffe3adc4d2ceba1aea12ad63382170f660728e23))
- **ui:** Redesign the cloud file browser and its dialogs ([e2fa1bd](https://github.com/ChristopherVR/ooxml/commit/e2fa1bd3dabe9c11683ab0e02b552efc65b1eb75))
- **visio:** Scale the width of letters by Char.FontScale ([fc410eb](https://github.com/ChristopherVR/ooxml/commit/fc410ebdfd9b88ec19560c249b8e8307e967cfdc))

### Bug Fixes

- **docx:** Block pre-protection undo on disabled form fields ([c1a9c28](https://github.com/ChristopherVR/ooxml/commit/c1a9c281f6282ff1586ecd660f8b90789587da81))
- **pptx:** Prune orphaned video caption tracks on save ([0946e66](https://github.com/ChristopherVR/ooxml/commit/0946e66c95bf6a34d0087a8ef275510d789031f7))
- **docx:** Compute LISTNUM and AUTONUM fields across endnotes ([1e0eca1](https://github.com/ChristopherVR/ooxml/commit/1e0eca13b53cd0c399ed9a81452e08082582a8d2))
- **docx:** Render m:nor equation runs in paragraph or own font in editing view ([587fbd5](https://github.com/ChristopherVR/ooxml/commit/587fbd575bd55aa68dd22df515e256c49f00d83f))
- **visio:** Apply Text dialog character properties at caret to next typed text ([8220b13](https://github.com/ChristopherVR/ooxml/commit/8220b131e7810db9b7800eb684ad66c86ea27043))
- **pptx:** Save explicit solid background colour over linked picture ([8a01a7c](https://github.com/ChristopherVR/ooxml/commit/8a01a7c9aad6d7e0513613258c27924d3552a8bc))
- **pptx:** Parse p:cBhvr/@accumulate into PptxAnimationBehavior ([120d911](https://github.com/ChristopherVR/ooxml/commit/120d911f59d70c43f86eedf0ab9a9d9c1fcea598))
- **math:** Escape quotes in the font name of equation text ([b282727](https://github.com/ChristopherVR/ooxml/commit/b282727b56e46a62e6b29fb9342661cec502ca07))
- **pptx:** Preserve mc:AlternateContent envelopes on shared-session saves ([2c8ef58](https://github.com/ChristopherVR/ooxml/commit/2c8ef581d5d316efef1fed9995b01ee20fd742ac))
- **pptx:** Prune deleted element assets from shared collaboration room ([a9c29e3](https://github.com/ChristopherVR/ooxml/commit/a9c29e35bb633d18ae1a0429e8c48cdbfef585b2))
- **pptx:** Give layout and master shapes their own markup copy on save ([42e6993](https://github.com/ChristopherVR/ooxml/commit/42e6993bf4e74584781868501f116bdb6194f596))
- **collab:** Wait for server sync confirmation before seeding shared Word rooms ([5e5b66a](https://github.com/ChristopherVR/ooxml/commit/5e5b66af1df4514ceddc0f277c70ea406c7fd2c7))
- **docx:** Measure content control tag widths in AutoFit table cells ([a666f82](https://github.com/ChristopherVR/ooxml/commit/a666f8246e7ad96db9112231b7d70446b1d7a094))
- **docx:** Clamp pre-mode-15 square floats and anchor line-relative floats pre-wrap ([a3c850f](https://github.com/ChristopherVR/ooxml/commit/a3c850f72ce1a57cd7487b5dda7f0001aa9a55eb))
- **diagram:** Apply labelPainter in legacy SmartArt family interpreter ([6f11ae6](https://github.com/ChristopherVR/ooxml/commit/6f11ae6d4a9f47c0e610c2e9ca35f28700f43710))
- **xlsx:** Match Excel 16.0 stored piece order when splitting Allow Edit Ranges ([d657d24](https://github.com/ChristopherVR/ooxml/commit/d657d242da32d8eca82080d644c579a357a37910))
- **pptx:** Apply explicit box-level textStyle edits over uniform hand-formatted runs ([d93d4a7](https://github.com/ChristopherVR/ooxml/commit/d93d4a7fd01b270393e5ef1454f85f4e6c6ed163))
- **pptx:** Resolve SmartArt themeLightColor through slide master clrMap bg1 ([d42b2ca](https://github.com/ChristopherVR/ooxml/commit/d42b2ca3a6fc74e5a59151a8d398445b369b7032))
- **pptx:** Keep a format given to every word over the box's own ([a25672e](https://github.com/ChristopherVR/ooxml/commit/a25672e05d5b469f26f821552337e4e90cb235e5))
- **core:** Write no smooth-sampling flag for pictures in PDF/A files ([41cdd5c](https://github.com/ChristopherVR/ooxml/commit/41cdd5c2c1772f6c48e43bb7b5bd0ae9c80a87bd))
- **visio:** Keep typed lines and joined paragraphs in order ([db9fbb5](https://github.com/ChristopherVR/ooxml/commit/db9fbb573cb1e2485b1303c415505d01aaeb3799))
- **drawingml:** Keep level and upright custom connector paths ([a50a985](https://github.com/ChristopherVR/ooxml/commit/a50a98585d3dcd012db77f1a876845849de88dfb))
- **xlsx:** Keep Excel's order for multi-range rules in cell shifts ([5e71f25](https://github.com/ChristopherVR/ooxml/commit/5e71f2538c04c6fface70eea5af2106829ee445c))
- **xlsx:** Keep PivotTable rules when fields or summaries change ([f4b2fca](https://github.com/ChristopherVR/ooxml/commit/f4b2fcaab20acd9ca194f3b5608d7e08c0bff951))
- **docx:** Draw theme-coloured icons in a document without a theme ([2e503ec](https://github.com/ChristopherVR/ooxml/commit/2e503ec239330edb87f135388f197d92f627b1b3))
- **diagram:** Keep one presentation point for each connector line ([35efd93](https://github.com/ChristopherVR/ooxml/commit/35efd93c19a295b74216ee54132a1a14f7926506))
- **pptx:** Keep more file traces out of the window clipboard ([345774b](https://github.com/ChristopherVR/ooxml/commit/345774bddcc47de40ff32c527af08a332e7a6f55))
- **pptx:** Give imported comment authors an id nobody has ([5cfa0f0](https://github.com/ChristopherVR/ooxml/commit/5cfa0f044bec0bcc77e56fc4a2a3aef90040222f))
- **pptx:** Copy long text that starts like a data address in time ([45b2bed](https://github.com/ChristopherVR/ooxml/commit/45b2bedf0c50f6d71ec734a2e2df92132c55d7d0))
- **visio:** Keep connectors glued and curved in desktop Visio ([32837b0](https://github.com/ChristopherVR/ooxml/commit/32837b065f018521bcd1a08dbfae678c065b119b))
- **visio:** Ungroup turned groups the way Visio does ([55e9608](https://github.com/ChristopherVR/ooxml/commit/55e96083742420e4abb7a3d0a7310153a4aa8cd9))
- **visio:** Keep the svg of a picture through a merge ([b19410d](https://github.com/ChristopherVR/ooxml/commit/b19410dc69ab69cd58353170311ec0eb8a417818))
- **visio:** Bound each figure of a metafile preview ([5b5364b](https://github.com/ChristopherVR/ooxml/commit/5b5364b7d53e1b954ed149b69c27353a673bb01f))
- **visio:** Do not draw a leftover svg over a new picture ([28e6bff](https://github.com/ChristopherVR/ooxml/commit/28e6bfffa2d8de42c3af1b9363d14a10d14d4bfd))
- **xlsx:** Move the headings when an open sheet turns round ([1a78c75](https://github.com/ChristopherVR/ooxml/commit/1a78c75cbc001ade791d200a1861f74eb33578ea))
- **xlsx:** Put cell text at the side Excel does ([c1ef1bb](https://github.com/ChristopherVR/ooxml/commit/c1ef1bbe625166b4753f0e1ebd85cba7b365073c))
- **xlsx:** Arrange drawings of right-to-left sheets as they show ([19dfc5b](https://github.com/ChristopherVR/ooxml/commit/19dfc5b85acaa155bc0bbf4b9b1ba5e8fa41740e))
- **xlsx:** Hit the column that a pixel of a right-to-left sheet shows ([f8b98e7](https://github.com/ChristopherVR/ooxml/commit/f8b98e7fa004ad0a0f10d31c485318bc0a8ab7dc))
- **xlsx:** Start data bars at the side of the window's first column ([c9724a3](https://github.com/ChristopherVR/ooxml/commit/c9724a361ca4f3cba784a1682b2a6ad05262606d))
- **ui:** Print the start of cut off text at the side it is at ([1a81cfe](https://github.com/ChristopherVR/ooxml/commit/1a81cfee931420c1aa1a7fae1e0ab47b9b4afea5))
- **automation:** Let a host stop a macro before its next request ([30035db](https://github.com/ChristopherVR/ooxml/commit/30035db393f0c2f9d2e2b292fce5817da474c9ad))
- **ui:** Withdraw macro consent when the host blocks the file ([7959b32](https://github.com/ChristopherVR/ooxml/commit/7959b32d6f4bc5147e4168c29d7605fb760514e5))
- **xlsx:** Keep linked macros to what the user was asked ([463eb81](https://github.com/ChristopherVR/ooxml/commit/463eb8156c1c92ee297b502baf7384c0706cbf87))
- **xlsx:** Run one macro at a time and save only between macros ([faa9e72](https://github.com/ChristopherVR/ooxml/commit/faa9e729441a2f1ddd7123123e3a6131a73cf54e))
- **pptx:** Leave deleted ink out of the saved file ([fc3ac44](https://github.com/ChristopherVR/ooxml/commit/fc3ac443ff7cea0249c1b58bd57019db4c5c94e1))
- **xlsx:** Search the rate of XIRR the way Excel does ([297c06e](https://github.com/ChristopherVR/ooxml/commit/297c06e9b54e52367efdf450c34ee4cb341926c1))
- **docx:** Align text in an exact-height row like Word ([5051cd7](https://github.com/ChristopherVR/ooxml/commit/5051cd71bca6b658744c34af4ac12dbbdd3dbdcf))
- **docx:** Fill a strip of 18 pt between wrapped pictures ([a8ce4c3](https://github.com/ChristopherVR/ooxml/commit/a8ce4c3a3219860b3e3971379d623569dc80e533))
- **docx:** Move a text box too tall for a page to a new page ([9ed8ae2](https://github.com/ChristopherVR/ooxml/commit/9ed8ae2121ee95d45557e23c91f7a168f4d4ebdd))
- **ui:** Keep test helpers out of the package and retry the read store ([56f2e10](https://github.com/ChristopherVR/ooxml/commit/56f2e10f06bfb1693c036ada3f78d0d9d96f4de4))
- **pptx:** Give a bullet without its own colour the colour of its text ([774a18c](https://github.com/ChristopherVR/ooxml/commit/774a18cd1c9810d3dbfaef35d61f18eeb1e18429))
- **pptx:** Keep design ideas from hiding or blurring the slide's text ([30fb805](https://github.com/ChristopherVR/ooxml/commit/30fb805791b07560caf81299a9175ba64c3faa30))
- **speech:** Report the sound when recognition gave no words ([895ff68](https://github.com/ChristopherVR/ooxml/commit/895ff68ad375786d7446e195fffba95910015d51))
- **xlsx:** Find XIRR rates within a hair of -100% ([119b632](https://github.com/ChristopherVR/ooxml/commit/119b6326c744c106845e48928ea9826e06635434))
- **diagram:** Rebuild SmartArt after two edits in quick succession ([e3a9f89](https://github.com/ChristopherVR/ooxml/commit/e3a9f89aec1cab4ee27348a470af63387aa76e1e))
- **diagram:** Move SmartArt shapes on the slide and in the file ([cc23735](https://github.com/ChristopherVR/ooxml/commit/cc23735db42acbeb2788ef529be9649aed754c87))
- **pptx:** Keep every shape of a SmartArt drawing laid out again ([1c2f0ac](https://github.com/ChristopherVR/ooxml/commit/1c2f0ac183cd978434aec2234e0feb9be9074a74))
- **pptx:** Keep the text colour of a SmartArt drawing laid out again ([c0de54e](https://github.com/ChristopherVR/ooxml/commit/c0de54eee76b57b86699a6ae4322d99d75afebbb))
- **diagram:** Leave a node its edge when another is put above it ([ac5bf29](https://github.com/ChristopherVR/ooxml/commit/ac5bf297511c301e820427a719317678ba9b05b1))
- **pptx:** Write no text body for a SmartArt shape without words ([bc1d53b](https://github.com/ChristopherVR/ooxml/commit/bc1d53b885931c853eb62bf45eb0ae600f5ee50a))
- **pptx:** Give PowerPoint a SmartArt tree that matches the nodes ([1f4c6f1](https://github.com/ChristopherVR/ooxml/commit/1f4c6f19964fc17a0c7e1ca8cc2af4b42ce85645))
- **pptx:** Keep the drawing of an edited SmartArt with pictures ([52ba7a9](https://github.com/ChristopherVR/ooxml/commit/52ba7a9819368330cd055eb365cc188885f0f7c4))
- **pptx:** Drop an undone SmartArt edit from the next save ([054211b](https://github.com/ChristopherVR/ooxml/commit/054211b226716d3b49b94b376377d333d7a85ca0))
- **pptx:** Keep SmartArt nodes beyond the number the editor holds ([ced935b](https://github.com/ChristopherVR/ooxml/commit/ced935b2511644af2b306fca486650709e463d10))
- **pptx:** Save a deck with SmartArt without a network ([5105b07](https://github.com/ChristopherVR/ooxml/commit/5105b07955dcb80c1957790bd1c3caecd5fe1894))
- **vba:** Number the theme colors of a macro as excel does ([7a0d641](https://github.com/ChristopherVR/ooxml/commit/7a0d641b024c91d0fdf3a5e945e015d6efebe27a))
- **xlsx:** Match find wildcards without backtracking ([afd6c15](https://github.com/ChristopherVR/ooxml/commit/afd6c15597be541f6c394627f4f48001d9bce448))
- **vba:** Forget what was computed while events are off ([1aa36e8](https://github.com/ChristopherVR/ooxml/commit/1aa36e87f2b7babdab704d2524aed0cca81e80b2))
- **vba:** Hold limits and protection in recorded edits ([2284a1b](https://github.com/ChristopherVR/ooxml/commit/2284a1b4aad263ec2b726dcb2f939d6009bc8b60))
- **docx:** Save a shared document whatever a co-author sent ([c40607d](https://github.com/ChristopherVR/ooxml/commit/c40607df341f5231dff03f742b137ac2c80ea78e))
- **docx:** Keep shared notes and headers whole when they are merged ([337ca9c](https://github.com/ChristopherVR/ooxml/commit/337ca9cd3745b609025538a4b7d4a71b8748f680))
- **docx:** Track rows and columns that are changed while sharing ([93b346f](https://github.com/ChristopherVR/ooxml/commit/93b346f3fad91b474545b722ec016f1157393e58))
- **docx:** Keep a sent batch until it is answered ([f4f04e0](https://github.com/ChristopherVR/ooxml/commit/f4f04e07d175ee4b9bbfa5d8f07d7cad9716044c))
- **docx:** Settle a note with somebody who joins between two edits ([cac3147](https://github.com/ChristopherVR/ooxml/commit/cac31479e615418d3eecda868a7598dbdb9b8a9e))
- **docx:** Place every older-mode table by its cell text ([108dab1](https://github.com/ChristopherVR/ooxml/commit/108dab1923c7c2e0feab248a3612b9b0c68e2ca0))
- **docx:** Size conflicting AutoFit columns as Word on unseen tables ([5003ff6](https://github.com/ChristopherVR/ooxml/commit/5003ff68f40ef71c520d4ff4eccb084cdca45430))
- **docx:** Lay out cell spacing beside unequal borders as Word ([079a002](https://github.com/ChristopherVR/ooxml/commit/079a002697fed612e1a263c57a2883b21d55ceef))
- **docx:** Keep column widths of a spaced table after a column edit ([73db9ab](https://github.com/ChristopherVR/ooxml/commit/73db9ab5d5ed6258731194a80a7c0f4d5d568b65))
- **visio:** Draw no line for a shape without geometry ([a65e8fd](https://github.com/ChristopherVR/ooxml/commit/a65e8fd37b8f20517774915ad8df9d3afd424498))
- **pptx:** Read stored summary zoom objects by position when saving ([dc0d2f6](https://github.com/ChristopherVR/ooxml/commit/dc0d2f68054464fc4c8b245b878924c60ff89f54))
- **pptx:** Ask Designer's provider once and hold to its answer ([487d875](https://github.com/ChristopherVR/ooxml/commit/487d8754599164e183aae82c1799537acfca79ad))
- **docx:** Keep the other notes when one is nested too deep ([ec07c11](https://github.com/ChristopherVR/ooxml/commit/ec07c1195ce0022c62fabc59cf4b0c410398ed2b))
- **vba:** Raise tab events when a sheet takes another's place ([af9ca45](https://github.com/ChristopherVR/ooxml/commit/af9ca45365a4015a61f098d4aa0464555328ef88))
- **xlsx:** Raise no Calculate event for formats and sizes ([99b0329](https://github.com/ChristopherVR/ooxml/commit/99b0329fab82800cf2c450f3fc3b8df45650a3dd))
- **docx:** Never bring back a note that somebody deleted last ([9bde2f7](https://github.com/ChristopherVR/ooxml/commit/9bde2f71a58c4834b2eda39c9f3771912e0254a5))
- **speech:** Judge a rehearsal only by what was heard ([51f4ca3](https://github.com/ChristopherVR/ooxml/commit/51f4ca3c4a9d98a994ded72538d28f77af2f184f))
- **proofing:** Take only answers and offsets that still hold ([1c67f88](https://github.com/ChristopherVR/ooxml/commit/1c67f884f5d572c85ba836c874a50d39dcbfef34))
- **pptx:** Read the tags of an exported drawing in linear time ([da8cfab](https://github.com/ChristopherVR/ooxml/commit/da8cfab7d9a8e510715541387de8049a0c786ed4))
- **pptx:** Keep groups and shapes that share an id ([de76337](https://github.com/ChristopherVR/ooxml/commit/de76337fe4c7b70fa79d74f5c23e7b89c03328de))
- **pptx:** Stop nested group effects doubling the pictures of a pdf ([e185dcc](https://github.com/ChristopherVR/ooxml/commit/e185dcc429118e5eb2e9492c917c42c7cf156c80))
- **pptx:** Place reflections as powerpoint does everywhere ([52d54cf](https://github.com/ChristopherVR/ooxml/commit/52d54cf355cba224fb6568a0917d3bf167ded041))
- **pptx:** Read copied text once and keep word order in exports ([fd91750](https://github.com/ChristopherVR/ooxml/commit/fd91750f75085300b9f716646fb23abde23f5e79))
- **pptx:** Save no broken angle for the shadow of a chart ([38df047](https://github.com/ChristopherVR/ooxml/commit/38df047044396ba92978c24f7d496706d6055b71))
- **pptx:** Draw theme table lines, tiles and fonts in exports ([4c6646e](https://github.com/ChristopherVR/ooxml/commit/4c6646e9c312d7742d813c2b6083209e622c5fac))
- **pptx:** Say when an export moves a line onto the edge of its shape ([4948e9e](https://github.com/ChristopherVR/ooxml/commit/4948e9e837f969ceb12ac1016cb655708082d0dc))
- **xlsx:** Write query tables that excel can open ([9c82f43](https://github.com/ChristopherVR/ooxml/commit/9c82f4368bd921a73219138223b0760444bcb2fe))
- **xlsx:** Apply colour sorts in sheet views saved by excel ([bb7838b](https://github.com/ChristopherVR/ooxml/commit/bb7838b1c94d88d7ab395351e85d00d3841234b1))
- **xlsx:** Compute and write pivot options as excel does ([0a48b61](https://github.com/ChristopherVR/ooxml/commit/0a48b61389881ba7e4fceae50946536ab1fa364b))
- **xlsx:** Filter, sort, freeze and tint as measured in excel ([8503a93](https://github.com/ChristopherVR/ooxml/commit/8503a9366cc20e9c09a0ef68c5643361d8775c83))
- **xlsx:** Shift up on a filtered sheet as excel does ([35df676](https://github.com/ChristopherVR/ooxml/commit/35df676a8b2b9bde18bc6493f8bb86234a08a706))
- **xlsx:** Ask before shift up deletes whole filtered rows ([c820789](https://github.com/ChristopherVR/ooxml/commit/c8207898c15340d9b88a29d5bbb8049d9fbe6167))
- **xlsx:** Keep queries whose name a defined name may not have ([a1763eb](https://github.com/ChristopherVR/ooxml/commit/a1763eb3fa9210189beb66f3b23d3c19112953b6))
- **xlsx:** Filter `does not equal` by value and join slicer items ([fae067a](https://github.com/ChristopherVR/ooxml/commit/fae067a3f9c25d34f5dbb7465ace587f04b73933))
- **xlsx:** Keep filtered-out rows when whole rows are deleted ([a64c8e3](https://github.com/ChristopherVR/ooxml/commit/a64c8e3658a03add637b51f4bd08e0d880d01bc4))
- **visio:** Show a shape while any of its layers is visible ([c916014](https://github.com/ChristopherVR/ooxml/commit/c916014e6e66a811feeddd5c866a91ce6de24f0f))
- **visio:** Clip pictures to the outline they name ([43d0856](https://github.com/ChristopherVR/ooxml/commit/43d08560a7e5c014f5a18291bff56d30829c3e6c))
- **visio:** Leave hidden groups out of select by type ([ebc2dcf](https://github.com/ChristopherVR/ooxml/commit/ebc2dcfd43a751a1f86c74e6f70f7e975afe188c))
- **visio:** Match Visio's glow, soft edges and arrowhead size ([1cf161b](https://github.com/ChristopherVR/ooxml/commit/1cf161beba74135a865484af881456bb43d92b86))
- **visio:** Keep glow and arrowheads right on lines with gaps ([a278ac8](https://github.com/ChristopherVR/ooxml/commit/a278ac855a91fbd01e4a68308b68cf47562cd40d))
- **visio:** Paint gradients over pattern 0 and theme shadow cells ([d97aaec](https://github.com/ChristopherVR/ooxml/commit/d97aaec554e6d4620ae0390d002e94da955f4e1a))
- **visio:** Bound group shadows and follow themes without one ([9168c04](https://github.com/ChristopherVR/ooxml/commit/9168c0486c5cab6c8528d3d9bf77b870b2ca3f48))
- **visio:** Keep bevel faces lit and turn 3-D groups as one scene ([09ba142](https://github.com/ChristopherVR/ooxml/commit/09ba142e00c9ede0de6df2f022be22225b3f0137))
- **visio:** Order and light the solids of turned groups as Visio does ([2d3f33a](https://github.com/ChristopherVR/ooxml/commit/2d3f33a8e5c8536dbdbce58631b6d0ee7a444f8a))
- **visio:** Give each themed cell the value Visio 16 gives it ([cb83a27](https://github.com/ChristopherVR/ooxml/commit/cb83a274a17f0de24aac07c51235c9104e74d981))
- **visio:** Write built-in themes that Visio itself follows ([eb6aa47](https://github.com/ChristopherVR/ooxml/commit/eb6aa4774e9407783586d2527790f451657d40b9))
- **visio:** Read the language tag visio saves for text ([064c3e2](https://github.com/ChristopherVR/ooxml/commit/064c3e27306e7aa9c81920ce5c0608bb83f54447))
- **visio:** Lay text lines out as visio does ([a278ae4](https://github.com/ChristopherVR/ooxml/commit/a278ae44b1aa09efa585adbcfe61e607759ef527))
- **visio:** Bound custom patterns and place them as visio does ([31d2079](https://github.com/ChristopherVR/ooxml/commit/31d207982a233c8834acb1105a8a24da9f917cc5))
- **visio:** Draw custom patterns once a whole drawing is read ([3ff7deb](https://github.com/ChristopherVR/ooxml/commit/3ff7debe4ca8168914d7c92af636cdb8b3ccca45))
- **visio:** Follow visio in right-to-left, asian and cased text ([181ad15](https://github.com/ChristopherVR/ooxml/commit/181ad15f8f1eaa7c9d1f832315187d523f4852e8))
- **visio:** Follow visio where a theme gives a shape no format ([e3e91dd](https://github.com/ChristopherVR/ooxml/commit/e3e91dd36ec668754079014593533766ec3a5613))
- **pptx:** Take an undone sound out of the slide timing again ([f20425a](https://github.com/ChristopherVR/ooxml/commit/f20425a080c9662c8872db45c23466b9fd8eae1f))
- **pptx:** Leave no spare picture behind for a new sound or video ([e66d615](https://github.com/ChristopherVR/ooxml/commit/e66d615271396680bff76a5fc9582f5adf6ec786))
- **pptx:** Keep a camera clip while others edit the presentation ([c868c82](https://github.com/ChristopherVR/ooxml/commit/c868c828e388fa46505608265d8fc7686a2fd8d5))
- **pptx:** Write no timing for a clip that was too large to share ([584cc54](https://github.com/ChristopherVR/ooxml/commit/584cc54ee2209bacea8921fae367c12e63aa5ac7))
- **pptx:** Save a new sound of a shared session once, not at every save ([904e9f1](https://github.com/ChristopherVR/ooxml/commit/904e9f1072a1ea485adfd0050c04878548b3ddb5))
- **visio:** Keep the space where centered text wraps ([601b8a3](https://github.com/ChristopherVR/ooxml/commit/601b8a3a744271feb79232f75f4dad953535fb17))
- **docx:** Draw a fixed table without a width as wide as its columns ([6a961bc](https://github.com/ChristopherVR/ooxml/commit/6a961bc42caa7740623cf75bb8b4f1358b1380ac))
- **docx:** Insert and delete columns beside merged cells as word does ([9dbf8b4](https://github.com/ChristopherVR/ooxml/commit/9dbf8b4553a3a9ad4dec3a3960335697f40925ee))
- **docx:** Draw outer borders at both ends of every table row ([8bea652](https://github.com/ChristopherVR/ooxml/commit/8bea6524fc5671c2ea7caa89541237e74fcac646))
- **docx:** Track the rows of a table that is inserted or pasted ([f359eac](https://github.com/ChristopherVR/ooxml/commit/f359eac93d62411967a3fcb25facdf817fb5c304))
- **docx:** Write new table rows and cells as word requires ([6bfe0f3](https://github.com/ChristopherVR/ooxml/commit/6bfe0f37661f9417303ebfe6a5ff2b556c782f97))
- **docx:** Save cell shares and shading again after undoing an edit ([5e9bab9](https://github.com/ChristopherVR/ooxml/commit/5e9bab926b85e847d868e02392424a68ee1844cc))
- **docx:** Keep a word paste with unclosed cells fast ([c934ded](https://github.com/ChristopherVR/ooxml/commit/c934dedc5b37b12e23d1ce3f8115abe4e6b48326))
- **docx:** Track the deletion of commented text ([300f415](https://github.com/ChristopherVR/ooxml/commit/300f4159f64d0af68f1f8fb2aeed7fb466e5d81d))
- **docx:** Resolve tracked changes in merged and nested tables ([f828950](https://github.com/ChristopherVR/ooxml/commit/f828950a94fad6105b366abae13439b6872ed392))
- **docx:** Resolve a tracked break before a table ([b23d11f](https://github.com/ChristopherVR/ooxml/commit/b23d11fd49601480f61a62b3a0e0f0b1e654269e))
- **docx:** Take paragraphs in cells of tables with merged cells ([a71c925](https://github.com/ChristopherVR/ooxml/commit/a71c9252784cbd7d845eccd30cc1ea8ba7778923))
- **docx:** Keep the cells of a table when text is deleted across them ([3f2b6b8](https://github.com/ChristopherVR/ooxml/commit/3f2b6b803c660a7b5426a00ad222f6f74faa5209))
- **docx:** Keep the cell that a selection only reaches ([102b1e7](https://github.com/ChristopherVR/ooxml/commit/102b1e76be1925683c3f88aa11adef1c39d20538))
- **docx:** Resolve a tracked empty paragraph before a table ([02bae2f](https://github.com/ChristopherVR/ooxml/commit/02bae2fdf0f38b701a727002c081cfd2440c4c97))
- **docx:** Save a paragraph with several VML drawings after typing ([4e565cd](https://github.com/ChristopherVR/ooxml/commit/4e565cdd5bd907d1f3578978b43014f2da5389d5))
- **core:** Keep notices of rights and bundler hints in the bundles ([87fe5e8](https://github.com/ChristopherVR/ooxml/commit/87fe5e80d0bde6a57a4e44cba3366d15a358492f))
- **docx:** Do not search for room at a wrap point far off the page ([5e4fe5f](https://github.com/ChristopherVR/ooxml/commit/5e4fe5f86efdecdda96477cc34f52cdd01d71ac0))
- **docx:** Give a drawing on its side the room that word gives it ([0e2a947](https://github.com/ChristopherVR/ooxml/commit/0e2a9477ea69ddffb3abe8df52ac04a8f3944583))
- **drawingml:** Run slanted wordart gradients from corner to corner ([f3dacf3](https://github.com/ChristopherVR/ooxml/commit/f3dacf37980055000d36632c61875c666adad2b8))
- **docx:** Refuse wordart and wrap points in protected documents ([a4d0ad6](https://github.com/ChristopherVR/ooxml/commit/a4d0ad611b8e44c6cd774a6d25f4b64c1c3f2374))
- **drawingml:** Take a wordart box without a width as no gradient fault ([4a99f9f](https://github.com/ChristopherVR/ooxml/commit/4a99f9fbff86c1a784aca48032fdcdbdba06a9ef))
- **docx:** Keep typing of others after undo beside a deleted picture ([5df7321](https://github.com/ChristopherVR/ooxml/commit/5df7321e4967b2d240e0003ac0ad11d030b5b94c))
- **docx:** Match a drawing whose copy names values it lacks ([260f5f7](https://github.com/ChristopherVR/ooxml/commit/260f5f7c3530595c2a5caeac8b088c8f1a9ce55c))
- **docx:** Keep a selected picture untinted in forced colours ([a7efe05](https://github.com/ChristopherVR/ooxml/commit/a7efe05d928caa12fb582a72b1d7a13d260ada50))
- **docx:** Keep editor helpers out of the pdf export ([c0dd372](https://github.com/ChristopherVR/ooxml/commit/c0dd372913f9326b26b35f68b209f6e713698f28))
- **pptx:** Keep right-to-left text of a pdf on its path ([5d56ec8](https://github.com/ChristopherVR/ooxml/commit/5d56ec802a5271e507b3f03f4bf65baaef120139))
- **pptx:** Give tiled fills in pdfs a shadow of their own outline ([4d47c06](https://github.com/ChristopherVR/ooxml/commit/4d47c06fc8e501dbd4f46700b6a3a0a6c0516b10))
- **pptx:** Place numbers and justified lines of right-to-left text ([ddc9fbc](https://github.com/ChristopherVR/ooxml/commit/ddc9fbc80e23f20901a2cdd810346abf12350a03))
- **visio:** Keep a group whose member is on a locked layer ([130dc16](https://github.com/ChristopherVR/ooxml/commit/130dc16b9f29e92d7b916ce06f2c030c016f0f2b))
- **visio:** Open a shared drawing for those who join it ([049c721](https://github.com/ChristopherVR/ooxml/commit/049c721c297e15fab45a002ed4213bd88f7ebde6))
- **pptx:** Order a hebrew line alone at a line break ([e05b942](https://github.com/ChristopherVR/ooxml/commit/e05b942332ffb2f6a003c6c19c254be3a0f2d1b2))
- **pdf:** Keep curved hebrew letters in the order shown ([a9566a9](https://github.com/ChristopherVR/ooxml/commit/a9566a9ff4485a7ca8547b1daccb143b5529b1ca))
- **pptx:** Break a shared paragraph without writing its words twice ([ab62bd8](https://github.com/ChristopherVR/ooxml/commit/ab62bd86d805a0a12b166fd91412bbc63c13ee9f))
- **pptx:** Keep words whole that two people change in a shared text ([d2c438f](https://github.com/ChristopherVR/ooxml/commit/d2c438f0a992a914b75ed2bc4550715c281aa154))
- **pptx:** Take typed words along when a text becomes SmartArt ([c20ae01](https://github.com/ChristopherVR/ooxml/commit/c20ae014a5918b520391fad8a91b73a7ec5eb290))
- **pptx:** Keep words typed beside a changed one in a shared text ([a46efd4](https://github.com/ChristopherVR/ooxml/commit/a46efd460a2d44153e6f8cbf4bf7599c48724db9))
- **pptx:** Decide between two versions of a word once one is typed ([6c80890](https://github.com/ChristopherVR/ooxml/commit/6c80890f14d43ea6b9ce406e8106c03e8ea5605f))
- **pptx:** Take a lost version of a shared word out as a whole ([75f0049](https://github.com/ChristopherVR/ooxml/commit/75f0049c9bb9d093ad45240f1bca0297db7c7b8b))
- **pptx:** Keep what stands next to a lost or undone shared word ([d9e790f](https://github.com/ChristopherVR/ooxml/commit/d9e790fdc114849b17a660bbb92bf773508633cc))
- **pptx:** Take a changed word with one before it as no conflict ([227f26c](https://github.com/ChristopherVR/ooxml/commit/227f26cd401f089870596a984b8bbef59eb0f9f5))
- **pptx:** Settle a shared word whose author left in the middle of it ([3416504](https://github.com/ChristopherVR/ooxml/commit/34165047c45b2b5bb317f52b9cdf34660324832a))
- **pptx:** Say of all parts of a shared word that they are written ([bf80d88](https://github.com/ChristopherVR/ooxml/commit/bf80d8816ab634a8e0d8d2184790ef2aac8e696b))
- **pptx:** Keep numbers with signs whole and emoji apart in shared text ([aff3b27](https://github.com/ChristopherVR/ooxml/commit/aff3b272860204bb6a14633004e3e9e70fd40f72))
- **pptx:** Keep a word typed beside one that was changed twice ([590e3c3](https://github.com/ChristopherVR/ooxml/commit/590e3c3cd6537f45222938a5981cd180d4703aac))
- **pptx:** Keep the words beside enter in a shared text ([942b4ed](https://github.com/ChristopherVR/ooxml/commit/942b4eddaf06a1fa67c8246308d2c542dd9b400b))
- **pptx:** Keep a number whole where two people put words in front of it ([04af946](https://github.com/ChristopherVR/ooxml/commit/04af9468bd172ec620fb11efe0dfda2b8aa3e60c))
- **pptx:** Keep new words whole where someone else adds a paragraph ([ee57984](https://github.com/ChristopherVR/ooxml/commit/ee57984d886e08fe5a6bd71343ed0b6581b92f19))
- **docx:** Bring notes and what else copied text names along ([b113b01](https://github.com/ChristopherVR/ooxml/commit/b113b0100eb4d4ad405d49a87f78439f893a8adc))
- **docx:** Keep a section break behind the paragraph it ends ([4e0fdd6](https://github.com/ChristopherVR/ooxml/commit/4e0fdd6b1d331674f6cb3db923e2332ca06473f2))
- **docx:** Drop a deleted note with a picture from the file ([2625921](https://github.com/ChristopherVR/ooxml/commit/2625921f98a747935329322ada48a77dfd2c242f))
- **docx:** Keep bookmarks exact beside new changes and comments ([785067a](https://github.com/ChristopherVR/ooxml/commit/785067a92ad84f8ed701e919bd42eb5bbd29b16a))
- **docx:** Keep the cells that a table is pasted over ([15422ae](https://github.com/ChristopherVR/ooxml/commit/15422aee6a18eb0c8baf087a31a30e2a416366b0))
- **docx:** End a cell with a line after a table pasted over it ([f2f9716](https://github.com/ChristopherVR/ooxml/commit/f2f97164ce3cff0102dbfcbc4ce93d1609e0c849))
- **collab:** Keep a note whose text someone else has moved when undoing ([883dd69](https://github.com/ChristopherVR/ooxml/commit/883dd691b0efc1004351ba6a08e3fe76b27056c1))
- **docx:** Keep old wordart, smartart and shadows that move ([8291ef7](https://github.com/ChristopherVR/ooxml/commit/8291ef7e03742b23e2282fdf136468b4058f9880))
- **docx:** Paste wordart and text boxes that word made ([291bfd0](https://github.com/ChristopherVR/ooxml/commit/291bfd0949c59c9ac1e96509d0234e38c0369c27))
- **pptx:** Keep a joined paragraph open to what others do in it ([82d0ca6](https://github.com/ChristopherVR/ooxml/commit/82d0ca6bae5758380a4572f8b0c66ce7aafe12fc))
- **drawingml:** Write a JPEG in browsers, which have no Buffer ([1c34cf6](https://github.com/ChristopherVR/ooxml/commit/1c34cf607a515cda38154ca5c80d71aad69c9655))
- **visio:** Give pictures the colours of Visio 16 ([f1a54d7](https://github.com/ChristopherVR/ooxml/commit/f1a54d742e2e6ebb603cd2fc1f73f5fe5530f7be))
- **visio:** Take each Asian letter's height from the font it is in ([40fadc0](https://github.com/ChristopherVR/ooxml/commit/40fadc0fef7d98b6ed96d41577ff5d15b291e487))
- **visio:** Cut raised text only where its size changes ([2f7e70f](https://github.com/ChristopherVR/ooxml/commit/2f7e70f3838374fd8cac246fee3a41a841b26e6a))
- **visio:** Set initial capitals before a text is broken into lines ([659910e](https://github.com/ChristopherVR/ooxml/commit/659910eec7cb6426806bb00991b26ab2fe6f5090))
- **visio:** Paint every shape on a colored layer as Visio 16 does ([8e636a1](https://github.com/ChristopherVR/ooxml/commit/8e636a1fe6c198db7cee7db7aff24014b0346a42))
- **visio:** Keep the layer color of fill patterns that are not drawn ([c462de7](https://github.com/ChristopherVR/ooxml/commit/c462de792eff60edd582f2ac31b537b3f3cebf54))
- **visio:** Read formatting from the shape, not from its layer color ([f564d77](https://github.com/ChristopherVR/ooxml/commit/f564d77c05995f1a16ce1153268898e1a20944c3))
- **visio:** Charge, scale and check the own paint of a shape ([fb85be1](https://github.com/ChristopherVR/ooxml/commit/fb85be1ca9d7ddf2b83e39af825f4d8873d60fd2))
- **visio:** Join the underline of raised letters to those beside them ([90f146f](https://github.com/ChristopherVR/ooxml/commit/90f146f96363f8533200cf0936053c864259f52d))
- **visio:** Paint group glows and reflections around all members ([eb9de66](https://github.com/ChristopherVR/ooxml/commit/eb9de66fc22797d41db6c0eba0a5f7ad605e595f))
- **visio:** Keep the light of a bevel in its reflection ([92e0c7b](https://github.com/ChristopherVR/ooxml/commit/92e0c7b4af9a32cbd4597e9fbba90a6b2db0c238))
- **visio:** Paint large group glows fast and shadow whole groups ([f8d676e](https://github.com/ChristopherVR/ooxml/commit/f8d676eaa3a07f17a2fc44fa7546bcd3ae10950f))
- **docx:** Paste a simple field of another page as its text ([378fdd3](https://github.com/ChristopherVR/ooxml/commit/378fdd36aff3886bb83cde9368d1e152cad8f4ff))
- **docx:** Put page breaks and what follows them where word does ([4eb7d13](https://github.com/ChristopherVR/ooxml/commit/4eb7d13535187ee2b26d5dc61f5edf6233dee795))
- **docx:** Hold older documents' wrapped objects on the paper ([f851b4c](https://github.com/ChristopherVR/ooxml/commit/f851b4c234fa50bac6c4b6ad424fc4404231e041))
- **docx:** Space footnotes as one story and keep text off them ([a593767](https://github.com/ChristopherVR/ooxml/commit/a5937670de20c3d0401fd7c5fca7d936a32b1757))
- **pptx:** Save the file of an embedded object after an undo ([694999f](https://github.com/ChristopherVR/ooxml/commit/694999f4a83a34f39282e0bdc9cb5c27f3fe2232))
- **pptx:** Drop replaced embedded files from a shared deck ([ad41937](https://github.com/ChristopherVR/ooxml/commit/ad41937e7b0c85ce8e4ca3b2999010261ff03374))
- **opc:** Escape every value in an object's drawn picture ([1d1b97d](https://github.com/ChristopherVR/ooxml/commit/1d1b97d625838b0d8ab7cc2ccb13878d4d26f0da))
- **xlsx:** Open and edit objects in workbooks that Excel saved ([9383fc4](https://github.com/ChristopherVR/ooxml/commit/9383fc4d5098e522864ee87a98d8fcaea3057692))
- **xlsx:** Never give an object the id of a note beside a control ([0b73688](https://github.com/ChristopherVR/ooxml/commit/0b73688bb8b8bcd4a6f66fe78570f5b93082f15f))
- **ui:** Store edits of a workbook that is too large to be drawn ([34d3567](https://github.com/ChristopherVR/ooxml/commit/34d3567db1c4002783f899476f8b3753b97dff59))
- **xlsx:** Keep a text box's text in place when its words change ([c905a2d](https://github.com/ChristopherVR/ooxml/commit/c905a2d3a2ae635f1a9bfad31244c3eaace3c11e))
- **xlsx:** Save turned shapes where a shared session has them ([7123391](https://github.com/ChristopherVR/ooxml/commit/71233911b97df14ffee38ade47ea684685f23984))
- **xlsx:** Save a copied table for people without its file ([a3a9921](https://github.com/ChristopherVR/ooxml/commit/a3a9921e2a56d05184b691013838683f5451c5ef))
- **xlsx:** Keep equal shapes of a shared sheet apart ([9b1b825](https://github.com/ChristopherVR/ooxml/commit/9b1b825759f071c88ff42330bcd9bc534715d057))
- **xlsx:** Undo theme and calculation changes in older rooms ([f971bf0](https://github.com/ChristopherVR/ooxml/commit/f971bf0afc5e5fcd6049643a831df6d354cbb53a))
- **pptx:** Give a shared slide a layout this file has ([3b0afa0](https://github.com/ChristopherVR/ooxml/commit/3b0afa04d71f1f094408635f156c29ff167b08b8))
- **pptx:** Save the notes page objects of a shared deck ([daf803e](https://github.com/ChristopherVR/ooxml/commit/daf803eca0a5a6a7bac46232c225b8af6209d969))
- **pptx:** Save a shared deck when a part is too large to share ([1823cda](https://github.com/ChristopherVR/ooxml/commit/1823cdaed8e45740cec233662b65f8cabc71fea3))
- **pptx:** Check that a shared part is the one asked for ([f45ddfd](https://github.com/ChristopherVR/ooxml/commit/f45ddfdb9640ea42218f4ecfd7ec10c31920bc89))
- **pptx:** Keep saving the shared file when a picture is too large ([9e591f7](https://github.com/ChristopherVR/ooxml/commit/9e591f7e7a15f4f8ab11983d6c4ceede11bf35f1))
- **pptx:** Go on without shared parts when a room cannot hold them ([8127331](https://github.com/ChristopherVR/ooxml/commit/812733177ccc925545e726fbf428e6e5154ebb59))
- **pptx:** Drop earlier versions of an object from a joiner's file ([744186c](https://github.com/ChristopherVR/ooxml/commit/744186cadd38758e2a554181d01050e8fab6866f))
- **pptx:** Share a slide that holds an element without an id ([0b897f8](https://github.com/ChristopherVR/ooxml/commit/0b897f8d9fbf09a567d99b8dc4c0f210454935c2))
- **pdf:** Place clip paths that have a transform ([d10f2e4](https://github.com/ChristopherVR/ooxml/commit/d10f2e461f27e0677ba7b16f7de97ab8e3e8ca01))
- **visio:** Keep thin lines of metafile pictures a pixel wide ([15edebd](https://github.com/ChristopherVR/ooxml/commit/15edebd755a8b99b76a4a9066a91c98ca089be84))
- **pdf:** Bound the clip paths of a drawing ([c138107](https://github.com/ChristopherVR/ooxml/commit/c138107ed3cd37f57a5f0c2d1ea134dc640808d9))
- **visio:** Dash and measure thin lines as visio does ([627b5cb](https://github.com/ChristopherVR/ooxml/commit/627b5cb8bb289b24f1abeb9316c48c47a4f36dd3))
- **drawingml:** Refuse a jpeg with too many scans before decoding it ([6d05e80](https://github.com/ChristopherVR/ooxml/commit/6d05e80f36376f4fb80ed2ec5273ab8a70804e78))
- **visio:** Keep the colours of filtered photos and wait in File ([e96e6e5](https://github.com/ChristopherVR/ooxml/commit/e96e6e51aa4418a566b5f067e490031a818f861c))
- **visio:** Leave pictures with a palette as they are when denoising ([8d371c4](https://github.com/ChristopherVR/ooxml/commit/8d371c497b82726e98db83cede5a49e22d85bc36))
- **visio:** Round the glow where a reflection inside it ends ([0d5c966](https://github.com/ChristopherVR/ooxml/commit/0d5c966a1a7f6e98840f81c54712d7266362abc1))
- **visio:** Turn the glow of a group with the group in 3-D ([6cf389b](https://github.com/ChristopherVR/ooxml/commit/6cf389b44f08b6b4823d28a12af4015f815d8ad3))
- **visio:** Paint the effects of small groups in webkit too ([cfd8fba](https://github.com/ChristopherVR/ooxml/commit/cfd8fba903379056cad98024fabca78a28b92a09))
- **visio:** Keep the legs of a cut reflection apart in a glow ([7d1c92c](https://github.com/ChristopherVR/ooxml/commit/7d1c92c3413578afc286532767610fdf69324271))
- **ui:** Say when cloud files cannot be shown and offer to try again ([d8ee43a](https://github.com/ChristopherVR/ooxml/commit/d8ee43abd9cb337b2150504f17bee164523d5069))
- **visio:** Read the transform of a drawn shape in linear time ([ad03190](https://github.com/ChristopherVR/ooxml/commit/ad031906c190fcedc5ea737412f3f04cc2083566))
- **pptx:** Keep text in number fields out of exported slide svg ([5880eca](https://github.com/ChristopherVR/ooxml/commit/5880eca339ac516c7514e3b680d5057f996ae3f3))
- **ui:** Escape media artwork colours and trim labels in linear time ([e6f52ae](https://github.com/ChristopherVR/ooxml/commit/e6f52aeed267f958c4bcf8465e2884c8e35c67ca))
- **visio:** Draw inherited and detailed polyline outlines ([6a62b81](https://github.com/ChristopherVR/ooxml/commit/6a62b817daef626827941c46948526bd8d686498))
- **visio:** Cut holes where filled geometry sections overlap ([644b430](https://github.com/ChristopherVR/ooxml/commit/644b430fa2da2b9dd478ac79e54eca82c242a0c6))
- **visio:** Keep curves whose equal knots differ by rounding ([bb86d7b](https://github.com/ChristopherVR/ooxml/commit/bb86d7b37f10e0ef850b29e0c0c7e8a5c52873a0))
- **visio:** Paint the fill of a shape under all of its lines ([886668c](https://github.com/ChristopherVR/ooxml/commit/886668ca3b27540787ac11a9d7b5ff7a23f106a8))
- **visio:** Draw ellipses whose control points are not at right angles ([095b22e](https://github.com/ChristopherVR/ooxml/commit/095b22ed774ad9e62ff2a9560738032f860ab7bd))
- **visio:** Leave out the geometry of a group in custom patterns ([fee4bd3](https://github.com/ChristopherVR/ooxml/commit/fee4bd3ee72a132b56b2e487f765be7ad78d35b9))
- **visio:** Fill straight across a MoveTo, and cut holes in patterns ([b201392](https://github.com/ChristopherVR/ooxml/commit/b2013926f18ef43efa5e2c8815721a73c78d7579))
- **visio:** Fill around an ellipse as Visio does ([5c1b106](https://github.com/ChristopherVR/ooxml/commit/5c1b106aad4963332313f95a56b31a8d3fea03ad))
- **visio:** Open drawings with very many long polylines ([34756fa](https://github.com/ChristopherVR/ooxml/commit/34756fa20860104cd300d0cc23b0f313cc3d0f44))
- **visio:** Keep holes open in effects, patterns and depth ([3011924](https://github.com/ChristopherVR/ooxml/commit/3011924011ae0c87137b8fd5a5f926b75bf0fcb5))
- **visio:** Bound the cost of solids and of long polylines ([211175d](https://github.com/ChristopherVR/ooxml/commit/211175d15d358250a43fea98d46132bf103cdff9))
- **visio:** Clamp themed colours after every transform ([9a5cb57](https://github.com/ChristopherVR/ooxml/commit/9a5cb57da1da46f7aabdb33864a48abd60afe16f))
- **visio:** Keep gradients that do not turn with their shape ([f00f4ac](https://github.com/ChristopherVR/ooxml/commit/f00f4ac6212b10f4d5d2f2101af9da046f073f91))
- **visio:** Span gradients over the painted outline ([b239fd7](https://github.com/ChristopherVR/ooxml/commit/b239fd7f1139aa50ce4980f7d68519864a436d9f))
- **visio:** Write equal gradients once and count them once ([54a69c8](https://github.com/ChristopherVR/ooxml/commit/54a69c8d929ab6083c256ef930d3b5162a42554a))
- **visio:** Let only the lines of a hatch cast a shadow ([346afd3](https://github.com/ChristopherVR/ooxml/commit/346afd337649ee80dad854509b9608cc6ccf1267))
- **pdf:** Share the colors of equal gradients and bound their links ([783ca37](https://github.com/ChristopherVR/ooxml/commit/783ca375e0a0d525c2e64ac9b800baa2ba346c9e))
- **visio:** Draw the shadow of a hatch without a filter ([c1302a1](https://github.com/ChristopherVR/ooxml/commit/c1302a13acc13fa02536d224ec8cb654ca8a6012))
- **visio:** Span gradients over the sections Visio counts ([d2debe0](https://github.com/ChristopherVR/ooxml/commit/d2debe0f82677aca7d54fd30e8b430cdb82342a1))
- **visio:** Keep the letters of flipped shapes readable ([ab599d1](https://github.com/ChristopherVR/ooxml/commit/ab599d17a2f561283517cf76e08c9e3f0681af33))
- **visio:** Use the last theme part's font when several share an ID ([fd6ffd0](https://github.com/ChristopherVR/ooxml/commit/fd6ffd0231749fa0ffa9228f3f69e3197813574d))
- **visio:** Draw fonts that are not installed in Calibri ([b9bb812](https://github.com/ChristopherVR/ooxml/commit/b9bb8120fe946cd4edb0900054ce2c41fb280de0))
- **visio:** Draw a group's own text in front of its members by default ([79f78ce](https://github.com/ChristopherVR/ooxml/commit/79f78ce2b1dca6d04ff5cbde9ecf8322f3f0edfd))
- **visio:** Place bullets and their text where Visio does ([2549d12](https://github.com/ChristopherVR/ooxml/commit/2549d12bc39d454ba6020bf694dabb43895e8d04))
- **visio:** Take 0 for text margins that are not saved ([2dd1e2c](https://github.com/ChristopherVR/ooxml/commit/2dd1e2cdd0887bd844f5d3ba7efdcd55d1122f64))
- **visio:** Raise letters of missing fonts as Calibri does ([005d91a](https://github.com/ChristopherVR/ooxml/commit/005d91ad3739beaf5c1b4e04ec564942a2d40cf3))
- **visio:** Order and underline lines that mix character scales ([c9f5d41](https://github.com/ChristopherVR/ooxml/commit/c9f5d41d33d4ea6a347974fe401279858cadb245))
- **visio:** Bound the size of bullets and the scale of letters ([2f910e0](https://github.com/ChristopherVR/ooxml/commit/2f910e01dfa5ae21fe1d832999285dc5c69ead78))
- **visio:** Leave the geometry of a group out of custom patterns ([fb97fbc](https://github.com/ChristopherVR/ooxml/commit/fb97fbcae6d511709e7c02565fec5836084356c4))
- **visio:** Open a drawing with a damaged line spacing ([9ade92b](https://github.com/ChristopherVR/ooxml/commit/9ade92b2eea02853585dcd5ba5784d3923a5f123))
- **visio:** Order and fill right-to-left lines as Visio does ([601d97a](https://github.com/ChristopherVR/ooxml/commit/601d97a85ddc30d1dac70559df8fc12579202297))
- **visio:** Keep flat shapes on a page full of solids ([6a3a9de](https://github.com/ChristopherVR/ooxml/commit/6a3a9de06d64cb5dd4a921fee0f1b0fbd0c07fef))
- **visio:** Leave out a gradient that is too large, not the drawing ([04ae0a0](https://github.com/ChristopherVR/ooxml/commit/04ae0a05d5f487130f54c4f3c4dc2c6bbf2419af))

### Performance

- **core:** Load the text order of the pdf text layer on demand ([c9ab1f7](https://github.com/ChristopherVR/ooxml/commit/c9ab1f7660cf6462a5a736dc911d403f662b7718))
- **core:** Load pdf gradient regions and text layer on demand ([8ef22c5](https://github.com/ChristopherVR/ooxml/commit/8ef22c5c0c16e56e4381f1dab2f4b6fc1e92f41b))
- **xlsx:** Load the reader of PivotTable formats on demand ([81d22f0](https://github.com/ChristopherVR/ooxml/commit/81d22f046a2e1089f3b6f793e5af52b2fed1aa62))
- **pptx:** Keep the validator and OLE editors out of the engine barrel ([a70df5f](https://github.com/ChristopherVR/ooxml/commit/a70df5f4b3ce1279ae90de7ed6199396f103bb04))
- **xlsx:** Cut unused engines from the loader, links and ods entries ([4f727e5](https://github.com/ChristopherVR/ooxml/commit/4f727e52c9666d9fd5ed94775622b23df55292ba))
- **visio:** Load picture, icon and object insertion on demand ([ca34a89](https://github.com/ChristopherVR/ooxml/commit/ca34a8908c08f0faecc30819552f44ff4c8ae93d))
- **xlsx:** Export the linked macro lookup from the main entry ([c5688fe](https://github.com/ChristopherVR/ooxml/commit/c5688fe2b8a48d8924689bd8eb8d8f2d7bc917c9))
- **embedding:** Keep the capability notes out of the bundle ([f62caa1](https://github.com/ChristopherVR/ooxml/commit/f62caa170e6dd4272850fc58c42d36e635c8fcd6))
- **docx:** Keep the chart reader out of the first download ([b808101](https://github.com/ChristopherVR/ooxml/commit/b808101cbc24e39e43d41ae7fdbe16f309ea4ab0))
- **pptx:** Let hosts leave unused core code out ([ab44ba9](https://github.com/ChristopherVR/ooxml/commit/ab44ba95790280482038cef980e34fc93f881503))
- **pptx:** Load the SmartArt part writers only for a save ([805f930](https://github.com/ChristopherVR/ooxml/commit/805f930c7365616c512cb7157fe9a5333efd7d3d))
- **pptx:** Match the connections of a large SmartArt in linear time ([0285f86](https://github.com/ChristopherVR/ooxml/commit/0285f864910d035b553384aa1869a173565f5e4c))
- **xlsx:** Read the target of a name without the formula tokenizer ([3874f34](https://github.com/ChristopherVR/ooxml/commit/3874f3414bd9746a7eb71b72ec76a9a3b9428204))
- **visio:** Keep 3-D scene and pattern painting out of the main entry ([9d406a4](https://github.com/ChristopherVR/ooxml/commit/9d406a4681f9a344e694d847e5d69ce9c2962752))
- **visio:** Load the page theme edit when a theme is applied ([7789b54](https://github.com/ChristopherVR/ooxml/commit/7789b549f1fb1bdbaea6558eb0d66c8fb6e5e0e5))
- **docx:** Read pasted word fields without a walk per comment ([869579e](https://github.com/ChristopherVR/ooxml/commit/869579e16b3f2e191425ff45df17e36571518713))
- **docx:** Read text effects without loading their writer ([799d87f](https://github.com/ChristopherVR/ooxml/commit/799d87fe77a3a2b7c1b628d00d248f20b0c3a888))
- **pdf:** Load the painters of wordart letters on demand ([e646cca](https://github.com/ChristopherVR/ooxml/commit/e646cca3447cde127f23d7204d65771bcab400e2))
- **xlsx:** Load what edits office wordart on demand ([2cb97b5](https://github.com/ChristopherVR/ooxml/commit/2cb97b5d9b951ff6ff7e03e1e631f00900450d39))
- **drawingml:** Keep the wordart css beside its other painters ([038eb50](https://github.com/ChristopherVR/ooxml/commit/038eb50caa53159e29bbc68cc3d7000f23a1ac6b))
- **core:** Leave comments out of the published bundles ([4be2ac6](https://github.com/ChristopherVR/ooxml/commit/4be2ac6d7c91924838a2d60fd940a43e3db5e79d))
- **pptx:** Order many right-to-left lines of a pdf in linear time ([6f19701](https://github.com/ChristopherVR/ooxml/commit/6f1970188575d3d2182e73a4373fe69081640f4b))
- **pptx:** Keep unused geometry out of the converter entry ([0109279](https://github.com/ChristopherVR/ooxml/commit/01092797bf20c855b05b70226be18b863f543413))
- Keep the parts of pdf lines out of the opening word editor ([0107a27](https://github.com/ChristopherVR/ooxml/commit/0107a271d34541d730206d0c529adf9b4416f4b2))
- **docx:** Load equation translations with their language ([c84d619](https://github.com/ChristopherVR/ooxml/commit/c84d619b2996c59d0f8bce257ed9ebfcb518e6ce))
- **pptx:** Keep typing in a shared text fast after many changes ([5727492](https://github.com/ChristopherVR/ooxml/commit/5727492330ad95a2071cb9c63e3ade45ae37bac0))
- **docx:** Read moved drawings apart from the save ([254cbed](https://github.com/ChristopherVR/ooxml/commit/254cbedd8657588662f88dc2886c9f276b7ff660))
- **automation:** Share the pdf writer ([8254a2f](https://github.com/ChristopherVR/ooxml/commit/8254a2f8ab307d4f6a1e53b26056ca98f8b44332))
- **visio:** Load the cutting of dashes with the pdf export only ([9b3cb39](https://github.com/ChristopherVR/ooxml/commit/9b3cb39357b95109bb84fe51315cfb3c9cfc54b4))
- **visio:** Load layer properties and page decorations when used ([d3067c2](https://github.com/ChristopherVR/ooxml/commit/d3067c2eb8cddadd5e9680014c81d39d1230a7f1))
- **automation:** Leave out the translations of the schema library ([cc8c136](https://github.com/ChristopherVR/ooxml/commit/cc8c1368c490dc5f50af9b8baa3801617a6075b2))
- **pdf:** Leave the comments out of the pdf writer ([4744c3b](https://github.com/ChristopherVR/ooxml/commit/4744c3b2888609b6f78ca4e36d104de6971190ad))
- **visio:** Leave the comments out of the visio bundles ([bd5cc16](https://github.com/ChristopherVR/ooxml/commit/bd5cc16edc19a282115c0572de705b3239b1bbbd))

### Refactor

- **pptx:** Give a copied slide its part mark as a new object ([fc971af](https://github.com/ChristopherVR/ooxml/commit/fc971af4ae4081429ff1fe059a15187a4e74bbc8))
- **pptx:** Move the SmartArt point merge to the save-only module ([ddbeb00](https://github.com/ChristopherVR/ooxml/commit/ddbeb0005d843bc15f54605c7a64a5d302574439))
- **docx:** Describe picture attributes above their list ([1aedc4a](https://github.com/ChristopherVR/ooxml/commit/1aedc4af7d49a94c56bc2531ab8418fdee49251f))
- **pptx:** Choose the shapes of a group where effects are drawn ([1c5846f](https://github.com/ChristopherVR/ooxml/commit/1c5846f8e69ae7fd939a3a64c879c867234fbd20))
- **visio:** Drop the unused group perspective note from pdf export ([5ebcb44](https://github.com/ChristopherVR/ooxml/commit/5ebcb4422547d20555dbb9bfe5df1dcba4c3b99f))
- **docx:** Find the end of a pasted element without es2023 ([d2e7750](https://github.com/ChristopherVR/ooxml/commit/d2e775080734e139e6f61609403cdf22037349e1))
- **docx:** Keep the pasted table readers out of the docx entry ([4eb9d28](https://github.com/ChristopherVR/ooxml/commit/4eb9d288b8c882bb758fbe14f042bb7ae3aa2eec))
- **geometry:** Find the reach of a cubic in one place ([56dd8c0](https://github.com/ChristopherVR/ooxml/commit/56dd8c04d90ac136db688ed37139af0ac4bf34e9))
- **xlsx:** Store and read embedded objects in one place ([cef5490](https://github.com/ChristopherVR/ooxml/commit/cef5490cd86f25fe76184159b401c901f64ff26b))
- **xlsx:** Say once what stays with one person's workbook ([2a435c1](https://github.com/ChristopherVR/ooxml/commit/2a435c163199f0e893e93afcb1dbd983564e388b))
- **xlsx:** Decide on shared groups beside the drawing order ([11d817c](https://github.com/ChristopherVR/ooxml/commit/11d817cc1d5f17fe64a49ce9d9e9479bcf74af94))
- **visio:** Keep the arithmetic of group effects in the core ([211c89f](https://github.com/ChristopherVR/ooxml/commit/211c89f79ef143b041d3efa182f4d80e3387670a))
- **visio:** Measure what effects surround in the core ([75e7e8a](https://github.com/ChristopherVR/ooxml/commit/75e7e8ab48a724451832af66c456fc4e12614692))
- **pdf:** Read clip paths in one place ([4dedc22](https://github.com/ChristopherVR/ooxml/commit/4dedc22d2b0ab97a63166033badf2ab6a03d427a))

### Documentation

- **docx:** Name the spaced tables that differ from word ([831d3f4](https://github.com/ChristopherVR/ooxml/commit/831d3f4db0aa37d47f67de937d2a288ca47fdd48))
- **drawingml:** Align the entry table of the core readme ([6192dce](https://github.com/ChristopherVR/ooxml/commit/6192dceb9dc75ebbe113b5b687006822e74b2d87))
- **pptx:** Say when a write-back to a shared file is refused ([026cee8](https://github.com/ChristopherVR/ooxml/commit/026cee8bb0f50cf157d5a3cd165d33f12ab7aa40))
- **visio:** Say what is left of the effects of groups ([3cc1caa](https://github.com/ChristopherVR/ooxml/commit/3cc1caa953b86ed5e40a4489b795773c8f2927ff))
- **visio:** Record the rules for the area of gradients ([5fc5611](https://github.com/ChristopherVR/ooxml/commit/5fc56112a3dd9242d2b55ec196543eb41a34713b))
- **visio:** Record what text placement closes and what stays open ([e6021b6](https://github.com/ChristopherVR/ooxml/commit/e6021b621dd6a56cb5385fccf73349c5e6d2a308))

### Testing

- **opc:** Give the linked-parts merge case room on CI ([2827214](https://github.com/ChristopherVR/ooxml/commit/2827214dbb9bf60335756b7a73c0ae0bca0b1a57))
- **visio:** Expect groups to take connectors glued outside them ([cddc986](https://github.com/ChristopherVR/ooxml/commit/cddc986557f825fc32858c41c4b8624d5d51c97a))
- **docx:** Record the picture colour export of the root entry ([1ed717b](https://github.com/ChristopherVR/ooxml/commit/1ed717bddea59bb4a21bbf1b512ae8ee91eddbb3))
- **xlsx:** List the linked macro lookup in the entry snapshot ([0fcc52f](https://github.com/ChristopherVR/ooxml/commit/0fcc52fd2e53c00f5e4bfe4f10ebe03181197dd5))
- **xlsx:** Check No Cell Icon above another icon rule ([b7eb17d](https://github.com/ChristopherVR/ooxml/commit/b7eb17d8c27c86da7728d6e7f847b315aefb3bac))
- **docx:** Pin the letters of an equation to the math font ([8cd3d0c](https://github.com/ChristopherVR/ooxml/commit/8cd3d0cd69f6f1bc7bfd6ebc4df262e2095b0e5b))
- **pptx:** Check the pictures of a SmartArt drawing saved again ([8a27cee](https://github.com/ChristopherVR/ooxml/commit/8a27ceef2526f8a5d4fc16f1ce96c2184c40d423))
- **pptx:** Check what PowerPoint needs of an edited SmartArt ([805cea9](https://github.com/ChristopherVR/ooxml/commit/805cea95e33d864abb586d82b6693525701bce86))
- **docx:** List the new export of the docx entry ([a61e26d](https://github.com/ChristopherVR/ooxml/commit/a61e26dc89a387a71864833d214e73cd13c369bd))
- **docx:** Make the slow case of shared notes plainly slow ([fd6ba12](https://github.com/ChristopherVR/ooxml/commit/fd6ba12e90114a24c0c5f1457d04a398e7851256))
- **vba:** Give the macro test book names, merges and live tabs ([d340845](https://github.com/ChristopherVR/ooxml/commit/d340845b43fc3410b53852dd5b89661ba961fbca))
- **docx:** Expect what Word measures for right-aligned tables ([f9cbf90](https://github.com/ChristopherVR/ooxml/commit/f9cbf90930e103c865b3e9e39b1c8c9b8ee83a1c))
- **pptx:** Follow Designer in the tests around it ([ddf0b71](https://github.com/ChristopherVR/ooxml/commit/ddf0b710c20c58734351dc3e5832ef43d2761c4d))
- **pptx:** Record that sideways text grows no table row ([889512c](https://github.com/ChristopherVR/ooxml/commit/889512c5f6e2b12e036d1a0cfd2b4dae34c80d16))
- **pptx:** Name the ends of a key without a half-anchored pattern ([8d456be](https://github.com/ChristopherVR/ooxml/commit/8d456be4c4e39656ec2a8cfe796ab6db79061ba9))
- **xlsx:** Open slicers, views, icon rules and queries in excel ([adbff4c](https://github.com/ChristopherVR/ooxml/commit/adbff4c84d9b0f7512826f2b82aa7c43856c4afe))
- **xlsx:** Let a star filter show an empty text as excel does ([02feed6](https://github.com/ChristopherVR/ooxml/commit/02feed6e11d438804754002676494caf31c7ae4b))
- **visio:** List the arrow placement helpers in the export snapshot ([2bd5c6d](https://github.com/ChristopherVR/ooxml/commit/2bd5c6dcc6ff247edfc0bf8aa8fb46d316f17193))
- **visio:** Record the shared cased-text exports ([602e1e6](https://github.com/ChristopherVR/ooxml/commit/602e1e6c4c589bd2110888803f0c2f85fa155a06))
- **visio:** Give the theme speed cases room on a slow machine ([d5902e0](https://github.com/ChristopherVR/ooxml/commit/d5902e0b88ac8431d840151dbce9bbab83cfc0ee))
- **visio:** Show the theme fixture with the bevel lit as in visio ([85ee55b](https://github.com/ChristopherVR/ooxml/commit/85ee55b8bc323762ef03b7b611ccc2435fe48ff1))
- **docx:** Expect our own copied tables to stay as they are ([dd1f5e4](https://github.com/ChristopherVR/ooxml/commit/dd1f5e43cacc0266ff9f9b539db691038db288b9))
- **xlsx:** List the export for the letters of a shape ([be8f9ef](https://github.com/ChristopherVR/ooxml/commit/be8f9efb8448b63091d1bbf70a043cef806c707f))
- **security:** Bound the time of many right-to-left lines in a pdf ([870f632](https://github.com/ChristopherVR/ooxml/commit/870f6327776489183d4adf10e845982d12a4b608))
- **pptx:** Give the marker of right-to-left text its direction ([76f589e](https://github.com/ChristopherVR/ooxml/commit/76f589edbfc4062edafe1cb0ef5ed8d9e7e8e483))
- **pptx:** Give the letters of the known words test every field ([b7ed502](https://github.com/ChristopherVR/ooxml/commit/b7ed502eea06ded221ad9ccd67249413ea47c2c1))
- **pptx:** Use paragraph ends in the case about new words beside one ([7e43f74](https://github.com/ChristopherVR/ooxml/commit/7e43f74517b9638bcda20a49c74054c50ffa90af))
- **opc:** Cover new, edited and shared embedded objects ([99de800](https://github.com/ChristopherVR/ooxml/commit/99de800cd07d3b1d4c86a7d47be502156dfab5d0))
- **docx:** Give the unclosed cells case room on a slow runner ([f8b72c9](https://github.com/ChristopherVR/ooxml/commit/f8b72c970fce392523fd4d0e9e9c3de312d84a0e))
- **xlsx:** Use what excel and yjs allow in two shared workbook tests ([bd3a921](https://github.com/ChristopherVR/ooxml/commit/bd3a921a8886f6aae0d528f8e286bb39569ce1a5))
- **visio:** Record shadows, turned groups and glows at their edges ([1666007](https://github.com/ChristopherVR/ooxml/commit/16660075459b801c9dec62cde696c906226ce737))
- **visio:** Compare nested glows, pdf pixels and webkit effects ([1c71438](https://github.com/ChristopherVR/ooxml/commit/1c714386d932d32eee1c7b0232e1e24823c8dd54))
- **xlsx:** Match acceptance names as text and escape test patterns ([7e20b0f](https://github.com/ChristopherVR/ooxml/commit/7e20b0fe9f10caea6a94f0943491b0c0b615e3fa))

### Build & CI

- Lint for text escapes written into attributes ([027036e](https://github.com/ChristopherVR/ooxml/commit/027036e1b5917e97a64830b9a40a2b8bd80934d4))
- **xlsx:** Find the smartart definitions without a build ([844da44](https://github.com/ChristopherVR/ooxml/commit/844da4457d867b640ae601e81055f14b591ee308))
- **deps:** Update ole2 to 0.19.0 ([781d638](https://github.com/ChristopherVR/ooxml/commit/781d63889e8ea373fb19c6a5ee9c922eba022dbc))

### Styling

- **visio:** Format the merge test of svg pictures ([cbc7e85](https://github.com/ChristopherVR/ooxml/commit/cbc7e85e0759b62f2e06d7e811cca787ca3fc52d))
- **docx:** Format the cell text selection ([fe31fde](https://github.com/ChristopherVR/ooxml/commit/fe31fded77f30bc662909da1c05c689b14039038))
- **core:** Format the bundler config ([427d18c](https://github.com/ChristopherVR/ooxml/commit/427d18c255d35fc892f5e9977c813906ad4e72ac))

## [3.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.5.0) - 2026-12-25

### Features

- **ui:** Follow a stored document while it is open ([3dfc137](https://github.com/ChristopherVR/ooxml/commit/3dfc137901105cb825c37c64725f299c3725f9bd))
- **ui:** Tell a storage which saves the editor makes by itself ([681a50b](https://github.com/ChristopherVR/ooxml/commit/681a50b9e43d00657cd4a73588c2cd37c698da2b))
- **site:** Follow onedrive files while they are open ([d5cc530](https://github.com/ChristopherVR/ooxml/commit/d5cc530a6bf2a56758bd98b60a0c2e2ec22de938))
- **xlsx:** Take over a newer version of an open workbook in place ([68cc177](https://github.com/ChristopherVR/ooxml/commit/68cc177598cabb34c1ebcd0be573b4ae2cf96f3d))
- **docx:** Give the blocks of a newer version the ids of an open one ([4ce51d2](https://github.com/ChristopherVR/ooxml/commit/4ce51d2a5b9f4f7b0eb20a5d481cfc4837449ead))
- **pptx:** Compare a newer version of a file with the open deck ([310ee59](https://github.com/ChristopherVR/ooxml/commit/310ee59f9ec3e519e38f2d445922b6e6140c9d14))
- **pptx:** Follow the file of the open deck while others change it ([5b17e30](https://github.com/ChristopherVR/ooxml/commit/5b17e30a44aad25b22b2a43b8ded5cad9791eee1))
- **visio:** Follow a drawing through versions that others store ([85bc7c0](https://github.com/ChristopherVR/ooxml/commit/85bc7c0d53fd895a6b5c5b86f055b0a856a6dcf5))

### Bug Fixes

- **pptx:** Ask when both versions move slides across one section border ([a11593f](https://github.com/ChristopherVR/ooxml/commit/a11593f108079829d72862652ccdfd3003479539))
- **visio:** Tell a new page from the deleted one whose id it has ([9d27bd4](https://github.com/ChristopherVR/ooxml/commit/9d27bd47506b1af6db41c0023ab4f6440ef1b6be))
- **docx:** Keep one set of note separators in a combined save ([d6208cd](https://github.com/ChristopherVR/ooxml/commit/d6208cdf687870065e285d218c1c3a9ff32c2cc1))
- **xlsx:** Match drawing relationships by what they lead to ([4d7e681](https://github.com/ChristopherVR/ooxml/commit/4d7e6810de0a26938f929d3b41f58ad184043804))
- **docx:** Keep edited separators and equal notes in a merge ([a1d4f25](https://github.com/ChristopherVR/ooxml/commit/a1d4f25737e780c14481ef50f358b09e6e6310da))
- **pptx:** Change only the named sections with a merge choice ([43a296f](https://github.com/ChristopherVR/ooxml/commit/43a296f15e67fc1a93d90661437af384735b30b0))
- **visio:** Give merged pages and masters names of their own ([5623743](https://github.com/ChristopherVR/ooxml/commit/5623743e3d8af74bc6e428119d32e97fe2b484bc))
- **pptx:** Never store a picked file over the host's live file ([d96a2a5](https://github.com/ChristopherVR/ooxml/commit/d96a2a5acf38ed04d0bfe8b334577dcadc771467))
- **visio:** Remember what a joined link dropped ([3276a2d](https://github.com/ChristopherVR/ooxml/commit/3276a2d5a9ebc97f07e36d4b946710c3d9b9dd27))
- **embedding:** Recognise a save that was stored without an answer ([af1228e](https://github.com/ChristopherVR/ooxml/commit/af1228e841b383e4f7a23785d2d08043c04c924e))
- **xlsx:** Drop undo steps that a remote change makes ambiguous ([b2ca280](https://github.com/ChristopherVR/ooxml/commit/b2ca28067edad3aff987e5a0ee9dcf14b33dee5c))
- **pptx:** Undo a live deck without losing notes or others work ([1a70374](https://github.com/ChristopherVR/ooxml/commit/1a70374e28a9ad64ba76e74950f618fb5a53929d))

### Performance

- **xlsx:** Keep the reader in one piece beside live changes ([048f043](https://github.com/ChristopherVR/ooxml/commit/048f04300f2642da8137484b527736b588f87e63))
- **ui:** Load live changes only where they are on ([7c3ffe2](https://github.com/ChristopherVR/ooxml/commit/7c3ffe2afa818ed3cbaba09b0b33743b7280bbc5))
- **ui:** Build live changes as an entry of their own ([5dda793](https://github.com/ChristopherVR/ooxml/commit/5dda793e620cab6537030dd9afe16611ebd2b658))
- **pptx:** Load the merge of two versions on demand ([7d0ce45](https://github.com/ChristopherVR/ooxml/commit/7d0ce45319eaed935a7198a3fe27047286c48be4))
- Keep visio's live changes out of the suite's start file ([88506b4](https://github.com/ChristopherVR/ooxml/commit/88506b48c7cc7683293a7176a18e7534f4e0917d))
- **embedding:** Load the merge of unanswered saves on demand ([ca6e3f1](https://github.com/ChristopherVR/ooxml/commit/ca6e3f1804f92edc4259d1bc7b3d9660cc36a48a))

### Refactor

- **xlsx:** Keep carried undo steps out of the start-up code ([dfeef81](https://github.com/ChristopherVR/ooxml/commit/dfeef819a9128cbad10eee5623f6862454e6c58b))
- **pptx:** State the raw XML field test of live changes once ([e0f6b0f](https://github.com/ChristopherVR/ooxml/commit/e0f6b0f2b2836379b6ef80b0a19793d069d0113d))

### Documentation

- Describe live changes of onedrive files ([0390deb](https://github.com/ChristopherVR/ooxml/commit/0390deb11341dba2f75278811e74bf662facf614))

### Testing

- **docx:** Cover separators named in settings without a prefix ([a3030b7](https://github.com/ChristopherVR/ooxml/commit/a3030b71c890dc9dbbcb6f4d15d4120b64c71ad2))
- **pptx:** Load the live code before the clock is faked ([c30317f](https://github.com/ChristopherVR/ooxml/commit/c30317f37abfe547b427a42e724b8edfe41d9954))
- **docx:** List the block helpers that live changes export ([8e19209](https://github.com/ChristopherVR/ooxml/commit/8e1920960c5c45a84dc62a6bc91cbf2801695cee))

## [3.4.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.4.1) - 2026-12-24

### Bug Fixes

- **pptx:** Read Strict Open XML themes, charts and percentage attributes ([5ff566c](https://github.com/ChristopherVR/ooxml/commit/5ff566caaa119ba24be5bf18a7ff7ebb8377a5de))
- **pptx:** Rebind connectors inside groups copied with member ids ([4039b8a](https://github.com/ChristopherVR/ooxml/commit/4039b8a49781e842c41d8b8a621160946bfbde68))
- **pptx:** Save explicit box textStyle edits on hand-formatted uniform runs ([20167c3](https://github.com/ChristopherVR/ooxml/commit/20167c31254c47d7339d73af4e12d331a6106e69))
- **docx:** Share separator notes when both versions add the first footnote ([d59beb4](https://github.com/ChristopherVR/ooxml/commit/d59beb4abdb4a6ee0ea611b3b9d7355d959885db))
- **xlsx:** Ignore renumbered drawing relationship ids during merge ([ce0c1c2](https://github.com/ChristopherVR/ooxml/commit/ce0c1c2aef27135cf989ff120386e82695fe1a59))
- **pptx:** Prune orphaned notes, charts and slide links on deleted slides ([26daacf](https://github.com/ChristopherVR/ooxml/commit/26daacfed799e74a588d8d8d2f3a09bad51267bd))
- **docx:** Read section marginLeftTwips and marginRightTwips in ruler sync ([1417d6c](https://github.com/ChristopherVR/ooxml/commit/1417d6c2a962311d3f5aee157c18273c503e5ed6))

## [3.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.4.0) - 2026-12-24

### Features

- **text:** Let a merge offer larger units where small ones fail ([3e12e35](https://github.com/ChristopherVR/ooxml/commit/3e12e3528b8fa000ad78bb9cc7e1c63b6b5e9243))
- **visio:** Offer a version for every overlap of two saved drawings ([a29e7d0](https://github.com/ChristopherVR/ooxml/commit/a29e7d069fdd8b475e546f1fa0f3a05a4c86d405))
- **xlsx:** Offer a choice for every overlap of two saves ([d5b637e](https://github.com/ChristopherVR/ooxml/commit/d5b637e0f6b2d0716109ecf63040d8e4fa5a687a))
- **opc:** Decide on macros and a custom ribbon as one unit ([8e24468](https://github.com/ChristopherVR/ooxml/commit/8e24468b3fba3ecda14e4809138ec37fe57677b8))
- **xlsx:** Choose macros and a ribbon with the other overlaps ([9ce039f](https://github.com/ChristopherVR/ooxml/commit/9ce039fa38ca9ce575de35d09b0129a60dda841c))
- **opc:** Merge saved Word and PowerPoint files part by part ([83d146d](https://github.com/ChristopherVR/ooxml/commit/83d146de841ee6240808b919635e3660d101eef4))
- **automation:** Let an editor resolve storage conflicts ([f4ad856](https://github.com/ChristopherVR/ooxml/commit/f4ad8561d6b9ba98e983d864dc20942f85a695fe))
- **automation:** Name a storage and recognise its conflicts ([61ab803](https://github.com/ChristopherVR/ooxml/commit/61ab80354dcfabef48c979c83efeeb0995d6c8f4))

### Bug Fixes

- **docx:** Write mail merge blocks in Japanese and Korean order ([318e46f](https://github.com/ChristopherVR/ooxml/commit/318e46f181f53bd1847eb2529071db71b4498431))
- **i18n:** Use the published Japanese and Korean terms in the core ([6193a3b](https://github.com/ChristopherVR/ooxml/commit/6193a3b6e6f30175d105b4c994868248bacd95d9))
- **xlsx:** Read the namespaces of an unknown extension as markup ([d8159bc](https://github.com/ChristopherVR/ooxml/commit/d8159bcf0977bbf5a8517c9540698514b3636a4e))
- **opc:** Keep untouched parts as saved and ask about a title alone ([9abb98f](https://github.com/ChristopherVR/ooxml/commit/9abb98ff80167067a28fb989ae544661058259d0))
- **automation:** Take merged bytes from another window ([252941a](https://github.com/ChristopherVR/ooxml/commit/252941a1d3a21f534f65c74afce2ed08f77ea9e4))
- **visio:** Keep name patterns of the merge linear ([16ab7e5](https://github.com/ChristopherVR/ooxml/commit/16ab7e5678d41bef9cf9e5ffe8304744febb8865))
- **docx:** Ask about a style that both versions added differently ([574120f](https://github.com/ChristopherVR/ooxml/commit/574120f7f28b6fe094641880a75e54bfd88ed09f))
- **xml:** Connect the places between which a merge moved an item ([424e656](https://github.com/ChristopherVR/ooxml/commit/424e6566ddb23ff8f99183998ce63afc11f030fb))
- **docx:** Name the paragraph of a choice inside a content control ([b12a417](https://github.com/ChristopherVR/ooxml/commit/b12a41706c204e6daf7a2ccc5646d9b4234ba40f))
- **opc:** Read each part once when a merge compares linked parts ([1a0c728](https://github.com/ChristopherVR/ooxml/commit/1a0c7287f7b277fdf559a331bb1a73772e5e3c0d))
- **visio:** Do not ask about a page that got its first connector ([91f76c7](https://github.com/ChristopherVR/ooxml/commit/91f76c78be3e47f962c489febba97f4f26e3f72c))
- **docx:** Merge files with many lists, styles or links in linear time ([5607104](https://github.com/ChristopherVR/ooxml/commit/560710466aedfcb51fb9edf8b99103a87c649a07))
- **visio:** Read numbers at the end of merged names in linear time ([97e20f7](https://github.com/ChristopherVR/ooxml/commit/97e20f76abf367b970a634c8efac93d2d0b44d51))
- **pptx:** Keep merged slide ids in the range PowerPoint accepts ([d30ed46](https://github.com/ChristopherVR/ooxml/commit/d30ed467fd2e59cefdfe8c9a46fdae5e63a61338))

### Performance

- **opc:** Keep the merge code out of the small entry points ([2381466](https://github.com/ChristopherVR/ooxml/commit/2381466c0cdc990bc14ce821f1c274b878cd4150))
- **automation:** Load what a save conflict needs with the conflict ([d62ffd3](https://github.com/ChristopherVR/ooxml/commit/d62ffd3bb8815eae66bd8ea27380a5d1b78c6e06))

### Refactor

- **visio:** Export the pieces a saved merge shares with rooms ([5bcb5c7](https://github.com/ChristopherVR/ooxml/commit/5bcb5c70095ee96e979303019e20aa4e3089c8cf))

### Testing

- **xlsx:** Cover save merges with cases and random edits ([87669bd](https://github.com/ChristopherVR/ooxml/commit/87669bd148c9d7dd5df8ea23d3ddcae6773df59e))
- **docx:** Cover notes that are missing before or after a merge ([c32c270](https://github.com/ChristopherVR/ooxml/commit/c32c270284b59e2444de0967b9eff40d3db429dd))
- **xlsx:** Open merge fixtures through the guarded opener ([d74141b](https://github.com/ChristopherVR/ooxml/commit/d74141bae1f9727fde035583082b137d2f36e4ca))

## [3.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.3.0) - 2026-12-24

### Features

- **pptx:** Bring slides between Strict and Transitional decks ([58051fb](https://github.com/ChristopherVR/ooxml/commit/58051fb84e2de50df22e6a15615cabe8f390e9aa))
- **pptx:** Bring slides of another slide size into a deck ([97e0b94](https://github.com/ChristopherVR/ooxml/commit/97e0b94054b431ba0c65d7121baff4c1205a9066))
- **pptx:** Let reused slides take the theme of the deck ([d9b5d0e](https://github.com/ChristopherVR/ooxml/commit/d9b5d0e2e92a3e5e6e66cfaf80ea251b02dd33e4))
- **pptx:** Draw TIFF pictures in SVG files made without a browser ([66bb39a](https://github.com/ChristopherVR/ooxml/commit/66bb39aee1e408765cff5e929255ccf9207c6777))
- **pptx:** Draw pictures that fill text in SVG files ([1947690](https://github.com/ChristopherVR/ooxml/commit/19476908a98e2b084d88441fec55d8decade0398))
- **pptx:** Export one slide as a presentation from the object model ([5530524](https://github.com/ChristopherVR/ooxml/commit/55305249922efc596f4291556cfa570c3500c3e9))
- **pptx:** Change text and zoom in notes page view ([8cb5dda](https://github.com/ChristopherVR/ooxml/commit/8cb5dda36d156f9fa9e3c7075a2842e028f42d8e))
- **pptx:** Switch the text direction of table cells ([b2a21d5](https://github.com/ChristopherVR/ooxml/commit/b2a21d5c9792192a53bb25a8aec2c071f879dcb6))
- **pptx:** Change a picture to an SVG, compress still GIF, WebP and BMP ([7ca0d1d](https://github.com/ChristopherVR/ooxml/commit/7ca0d1deefe568401726dd593eaa8c3c4452bf28))
- **xlsx:** Print picture colour adjustments in the worksheet pdf ([d6e330c](https://github.com/ChristopherVR/ooxml/commit/d6e330c118e92089077961c057c802eade160a65))
- **xlsx:** Print picture shapes, borders, shadows and glow in the pdf ([059d8cd](https://github.com/ChristopherVR/ooxml/commit/059d8cdfeb253a3bf79696e7b4358fed42719235))
- **xlsx:** Keep turned, mirrored and cropped pictures in ods files ([5a9d75b](https://github.com/ChristopherVR/ooxml/commit/5a9d75b1a912ee7c70e364e0978ae91691fcc97e))
- **xlsx:** Keep arrowheads, dashes and text spacing in ods files ([049b353](https://github.com/ChristopherVR/ooxml/commit/049b3531518711f5b896ceb9a89406a87823ec11))
- **xlsx:** Apply the 3-d camera of a whole group of shapes ([d771902](https://github.com/ChristopherVR/ooxml/commit/d771902196c538afb95f81c2076b62b8d0479318))
- **docx:** Paste copied shapes, text boxes and charts as themselves ([dbf24c5](https://github.com/ChristopherVR/ooxml/commit/dbf24c5a9d059e84cb946cbbcb001d5fcfd54c69))
- **docx:** Format new comments and replies, with undo in the box ([40605c1](https://github.com/ChristopherVR/ooxml/commit/40605c1f635cee5d49a2c119a0c7b63ed0480822))
- **docx:** Read and set legacy form fields from Word macros ([0c73356](https://github.com/ChristopherVR/ooxml/commit/0c7335684a4ffbfbe48e33f3375609587144c143))
- **docx:** Update USERNAME, USERINITIALS and TEMPLATE fields ([25c97fe](https://github.com/ChristopherVR/ooxml/commit/25c97fe85d2406f811e27bf0415b127adf2812ce))
- **visio:** Format the text typed next at the insertion point ([60f7468](https://github.com/ChristopherVR/ooxml/commit/60f74683a5a69e14d2ce5483d8ed79902f5cd3e1))
- **visio:** Choose the columns when importing an org chart ([f9afec0](https://github.com/ChristopherVR/ooxml/commit/f9afec02bfccb1b9d01b8d6d2293a34729d98fd9))
- **visio:** Protect the drawing with Protect Document ([302beda](https://github.com/ChristopherVR/ooxml/commit/302bedab3e4e004fddce163f9a9ef6683caa4c9d))
- **pdf:** Fade gradient outlines by the opacity of each stop ([d37a2c1](https://github.com/ChristopherVR/ooxml/commit/d37a2c1c708850305f40241cebddb403d9b09c51))
- **visio:** Compress and balance GIF and TIFF pictures ([9708a37](https://github.com/ChristopherVR/ooxml/commit/9708a37b896923bc4190dd7b88c1150601513890))
- **visio:** Edit help, copyright and data texts in Shape Name ([567a425](https://github.com/ChristopherVR/ooxml/commit/567a42578af12c363eb5159b014efd36dcbfd2f3))
- **ui:** Run UserForms with multi-line text boxes ([aa60bf6](https://github.com/ChristopherVR/ooxml/commit/aa60bf60b0b88c7248da2a075ecb49f0f2784c2a))
- **docx:** Set line spacing, indents and flow options from macros ([3a0aeec](https://github.com/ChristopherVR/ooxml/commit/3a0aeec5da7228ce38e4f8763b78ad6835300640))
- **chart:** Draw category levels in columns beside horizontal bars ([9ae8112](https://github.com/ChristopherVR/ooxml/commit/9ae81126bbc534ec7ce7e81672b300793b5d84cb))
- **email:** Print EMF and WMF pictures of a message ([b419fae](https://github.com/ChristopherVR/ooxml/commit/b419faea138d03dd315e0cb71537ae2e03d09000))
- **xlsx:** Let Range.Font read and change the runs of rich text ([41e2f45](https://github.com/ChristopherVR/ooxml/commit/41e2f45aa0fabeb82f4fbfa8781ba47d6ad19cf3))
- **email:** Scale a reused SVG symbol to its view box ([ca20077](https://github.com/ChristopherVR/ooxml/commit/ca20077446c260c789df3c92e2c22f56cc1290fb))
- **pptx:** Report conflicts when rebasing edits to existing shapes ([542c4b6](https://github.com/ChristopherVR/ooxml/commit/542c4b61711b80b177ffbf7ef5ec6d53fe543bed))

### Bug Fixes

- **pptx:** Leave the sound or video of a deleted clip out of the file ([e399298](https://github.com/ChristopherVR/ooxml/commit/e3992988d7b46c5be816aef94a7481d732a94e60))
- **pptx:** Recolour GIF, BMP and TIFF slide backgrounds everywhere ([235f1dc](https://github.com/ChristopherVR/ooxml/commit/235f1dc5453a97cd849b59dea3e4158585643b09))
- **xlsx:** Keep the proportions of quarter-turned worksheet shapes ([fdac2f0](https://github.com/ChristopherVR/ooxml/commit/fdac2f0c1491df1a5c0ac1fa53ef20a29c116912))
- **xlsx:** Draw icon rules with a threshold on another sheet ([9f79bfa](https://github.com/ChristopherVR/ooxml/commit/9f79bfa783692310198f1146d33155445f89445d))
- **docx:** Leave deleted pictures out of the saved file ([62720a1](https://github.com/ChristopherVR/ooxml/commit/62720a197ffa0575e504bd942277de69b2b3f04d))
- **docx:** Keep linked pictures through cut, copy and move ([f75ae63](https://github.com/ChristopherVR/ooxml/commit/f75ae63a7867709b50a0fda1b2cbf0247c789141))
- **opc:** Ask OCSP responders about certificates correctly ([b29baf1](https://github.com/ChristopherVR/ooxml/commit/b29baf1218aaaa4144d08dbacb5bf5f3c927eccd))
- **visio:** Say when formulas keep formatting from changing ([273eeb9](https://github.com/ChristopherVR/ooxml/commit/273eeb94e3f9a7b757b8b60b57fc8a32fffb512d))
- **visio:** Write new sections before the Data texts of a shape ([1415fc2](https://github.com/ChristopherVR/ooxml/commit/1415fc2090b0e587578be4806d101c09b1f5d7ad))
- **docx:** Do not paste a drawing into a locked document ([7f2b179](https://github.com/ChristopherVR/ooxml/commit/7f2b1791721d75d06bed51c2b31036bdf81d8b8f))
- **opc:** Ask no responder without the certificate of the issuer ([8b967a7](https://github.com/ChristopherVR/ooxml/commit/8b967a7855f8938ca65545d0e611e84511c1a411))
- **pptx:** Drop the slide links of SmartArt from an exported slide ([b15f0e2](https://github.com/ChristopherVR/ooxml/commit/b15f0e268dd9f22449060a89540d07c0f6715520))
- **vba:** Update the interpreter to 0.2.131 and close forms on Reset ([#1174](https://github.com/ChristopherVR/ooxml/issues/1174)) ([058fc82](https://github.com/ChristopherVR/ooxml/commit/058fc8208b8e460153e92f71ac7c2194f31feade))
- **pptx:** Preserve peer edits between changes in a paragraph ([19a6cd6](https://github.com/ChristopherVR/ooxml/commit/19a6cd6b1d1268d5ac8dcef76ab7faff8b7f8ec4))
- **pptx:** Verify native slide and shape IDs before checked rebases ([d85dacf](https://github.com/ChristopherVR/ooxml/commit/d85dacf9bc1c762d69ef99bdfbec9af0e0635e96))
- **pptx:** Keep a rewritten sentence whole when a peer edits it ([a3a1652](https://github.com/ChristopherVR/ooxml/commit/a3a165271bd0fb8b98c237bf77913c4ff9449e3b))
- **docx:** Draw nothing for hidden legacy shapes ([5b57442](https://github.com/ChristopherVR/ooxml/commit/5b57442704a1a3152a9719e4a40b91e6dbbeda3d))
- **docx:** Break pages between the rows of a turned merged cell ([5a4ea1d](https://github.com/ChristopherVR/ooxml/commit/5a4ea1d7d91cf7fa3c5c9a13e814cd684e9e76ba))

### Performance

- **docx:** Load picture, crop, style and paste dialogs on demand ([0867311](https://github.com/ChristopherVR/ooxml/commit/0867311393bc124b35eecd93acb7d19b29103cfc))
- **core:** Load the Basic library reader of macro runs on demand ([905ed07](https://github.com/ChristopherVR/ooxml/commit/905ed0754a9428afab97e53b6adccd9c98734efa))
- Load the code of rare edits only when they need it ([c632fd0](https://github.com/ChristopherVR/ooxml/commit/c632fd04b115f2a1dea048680a4c396688154344))

### Refactor

- **pptx:** Move two text edit rules from the ui to the core ([0ee4186](https://github.com/ChristopherVR/ooxml/commit/0ee4186c5921e990e9ed203b9d6745039fc2e141))

### Testing

- **visio:** Record the protection parts in the public surface ([8b1794c](https://github.com/ChristopherVR/ooxml/commit/8b1794cc48cb11f0e37909ff137aebb0bafb7f38))
- **xlsx:** List the new exports for turned shapes and pictures ([48b761e](https://github.com/ChristopherVR/ooxml/commit/48b761e92e51d0dc9733522f1907d993304eb267))

## [3.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.2.0) - 2026-12-24

### Features

- **pdf:** Embed CID-keyed CFF fonts as the glyphs used ([6344c89](https://github.com/ChristopherVR/ooxml/commit/6344c895b06e8c709408ca58345145ab55503dbe))
- **pdf:** Cut shapes, outlines and pictures by any clipping path ([742e9b1](https://github.com/ChristopherVR/ooxml/commit/742e9b13ad1edc34ac2f94fcb6290e80e013b2a0))
- **pdf:** Read mesh shadings of triangles and patches ([32ea74b](https://github.com/ChristopherVR/ooxml/commit/32ea74b94194c3ece4f7b5592de51c67be3a6a27))
- **opc:** List merge overlaps in word and powerpoint files ([cfb09d2](https://github.com/ChristopherVR/ooxml/commit/cfb09d2a8324677c333be047e4048a7f92dbaf08))
- **xlsx:** List merge overlaps in workbooks and visio shape text ([9e37856](https://github.com/ChristopherVR/ooxml/commit/9e37856c913d3191583da0940a16047b3b125b07))
- **collab:** Save a chosen version for each storage conflict overlap ([30b1121](https://github.com/ChristopherVR/ooxml/commit/30b1121bfff11f0ca42df115117fa30e2de3031b))
- **drawingml:** Convert OBJ, STL, PLY and 3MF models to GLB ([4205534](https://github.com/ChristopherVR/ooxml/commit/420553405e4a62007eda6a5021f07327755fc31e))
- **ui:** Insert OBJ, STL, PLY and 3MF models in the Office editors ([7cbe9f3](https://github.com/ChristopherVR/ooxml/commit/7cbe9f35e52ea2cf89a5bc8ec0cd0c15629a54df))
- **xlsx:** Let a recalculation pause and resume ([c3d3deb](https://github.com/ChristopherVR/ooxml/commit/c3d3deb4fbf020dfeafdcd66b96ae70f9d6144f4))

### Bug Fixes

- **geometry:** Keep every part of a cut region and bound its cost ([36479a6](https://github.com/ChristopherVR/ooxml/commit/36479a616551fe657a8654d6612979a4fc5520da))
- **pdf:** Keep small holes of clips in page-sized shapes and pictures ([6041c03](https://github.com/ChristopherVR/ooxml/commit/6041c03a3d092a3e8349cfcf2862f24ae32e8274))
- **pdf:** Bound the memory of meshes and report oversized ones ([474a25d](https://github.com/ChristopherVR/ooxml/commit/474a25df150f08f8c1f17bbf90a2ec348d1d9129))
- **opc:** Keep whole-file recovery where a version moved content ([f354a52](https://github.com/ChristopherVR/ooxml/commit/f354a522fdb2e82683fadfe3b5f1cb0bb3d9b7bf))
- **drawingml:** Bound and correct the import of 3D models ([f5ed9f1](https://github.com/ChristopherVR/ooxml/commit/f5ed9f188bfe68c19ffbc58645b5bfc901fb815e))
- **xlsx:** Finish paused results for binary saves and new sessions ([ad7ef93](https://github.com/ChristopherVR/ooxml/commit/ad7ef93e20cff70180841dabcef12ecd9bfb7fe8))
- **xlsx:** Never merge an edit onto a row or column that moved ([882b573](https://github.com/ChristopherVR/ooxml/commit/882b5737c5f9b87b90edb39adaaf8d7a1cd91090))

### Testing

- **pdf:** Read whole pictures from the crop the PDF reader gives ([4d9eebe](https://github.com/ChristopherVR/ooxml/commit/4d9eebefc902f187003c979cc2b342a2b3ea5f06))

## [3.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.1.0) - 2026-12-23

### Features

- **pptx:** Render package-backed collaboration media ([ec97dc9](https://github.com/ChristopherVR/ooxml/commit/ec97dc9a344c40f0447f021b9850b098970dcbd2))
- **pptx:** Publish collaboration media after host storage ([4bf45a2](https://github.com/ChristopherVR/ooxml/commit/4bf45a2fcb070c160d78ebd8abf86bf45e964a51))
- **docx:** Run a line past every picture that wraps both sides ([c702403](https://github.com/ChristopherVR/ooxml/commit/c702403e04548c3c12899df653fb2b079e876cb6))
- **docx:** Size autofit columns from percent gaps and wide merges ([ee3759c](https://github.com/ChristopherVR/ooxml/commit/ee3759c65551b901f291321ae7ec4ea7b3b78788))
- **docx:** Turn the text of cells in nested tables ([c81e7f5](https://github.com/ChristopherVR/ooxml/commit/c81e7f526fbdf0d852d375cfeb7dd9acb0665c9a))
- **docx:** Break words between characters with word wrap off ([710b9d6](https://github.com/ChristopherVR/ooxml/commit/710b9d6d1f74b4aed10be793dfc4dfdec438f7e4))
- **docx:** Lay out right-to-left lines from their right edge ([81ea2be](https://github.com/ChristopherVR/ooxml/commit/81ea2be44c5960a79037fbfe39147cb1210a6a49))
- **docx:** Import RTF replies, format changes, margins and row starts ([d0ce220](https://github.com/ChristopherVR/ooxml/commit/d0ce220355fa0610936761b60b8a7069f65b242a))
- **docx:** Draw VML tiles, corner sizes and plain legacy WordArt ([b0ab1cc](https://github.com/ChristopherVR/ooxml/commit/b0ab1ccfc5a915d59c258821dae8d71ca278ba31))
- **docx:** Show altChunk comments and archive pictures by location ([3e0416e](https://github.com/ChristopherVR/ooxml/commit/3e0416e4e3f0a5d34791ff0ddca939d8f93acf50))
- **docx:** Merge VML text boxes and fields that end in a table ([b4b5bd8](https://github.com/ChristopherVR/ooxml/commit/b4b5bd854483820e0be9950013bd8061ac80e99c))
- **math:** Edit equations with formatted signs and script letters ([5334b58](https://github.com/ChristopherVR/ooxml/commit/5334b58e5411cad33c57b2cfbbd8e7716607804c))
- **visio:** Group lines with free ends and ungroup turned stencils ([ec37a4a](https://github.com/ChristopherVR/ooxml/commit/ec37a4ae11cc32d6fc0ef9eabc4a3fd0173b61f1))
- **vba:** Give macros MatchEntry and a With form's Initialize ([2fa30eb](https://github.com/ChristopherVR/ooxml/commit/2fa30eb76fb7d56c1440c86a68e3ce713f258963))
- **visio:** Run ordinary ShapeSheet functions in validation rules ([517a73b](https://github.com/ChristopherVR/ooxml/commit/517a73bb9e6408af7afe375b93c1762d13574e01))
- **visio:** Change the type of an org chart position ([5a7b2d2](https://github.com/ChristopherVR/ooxml/commit/5a7b2d28b31b14006c4f2bad3b35aa7b50310d50))
- **diagram:** Turn SmartArt labels the way Office does ([31ea83d](https://github.com/ChristopherVR/ooxml/commit/31ea83daf9fb540fc6c5659b8e8dfe33f84aaa9a))
- **diagram:** Fill SmartArt shapes by their style label ([696221c](https://github.com/ChristopherVR/ooxml/commit/696221c2193dd02b3a0897ee0a50da3c1c9c496a))
- **docx:** Bookmarks of every story in insert, go to and text boxes ([b6c725f](https://github.com/ChristopherVR/ooxml/commit/b6c725f61aefe05715bba5ffb0b7f10bec685ebb))
- **docx:** Share the definition of a list made in a shared document ([414d9f0](https://github.com/ChristopherVR/ooxml/commit/414d9f0f57ae93db8f38bc212eb6cff98b7273c2))
- **docx:** Give a control its state back when an edit is rejected ([2dc111c](https://github.com/ChristopherVR/ooxml/commit/2dc111c98c25adbb7173ffca3e97bef4d18b6b4c))
- **docx:** Find and remove invisible content in inspect document ([e5ab3ab](https://github.com/ChristopherVR/ooxml/commit/e5ab3ab912d845ff9166984df5d8e69d329470e4))
- **docx:** Draw objects and change links in comments ([f8c75eb](https://github.com/ChristopherVR/ooxml/commit/f8c75eb155a2e747cae87488b6a4566e0d93cc1c))
- **xlsx:** Open several windows on one workbook ([96406ae](https://github.com/ChristopherVR/ooxml/commit/96406ae1851e839fb4e60a4887db63a9fb15af46))
- **xlsx:** Share slicers and timelines in a room ([6db6206](https://github.com/ChristopherVR/ooxml/commit/6db6206509f7c1bd500f98844be4d5060a5f3e8a))
- **xlsx:** Show icon rules with the user's own icons and a formula ([6a91cc1](https://github.com/ChristopherVR/ooxml/commit/6a91cc12d4a0f290f1709c516ff03809eed030c9))
- **pptx:** Fill table cells with a picture and add Table Background ([4c80d04](https://github.com/ChristopherVR/ooxml/commit/4c80d04978d8f96268da566f28850e03392ed867))
- **docx:** Give a room's lists small numbers in a saved model ([ca13944](https://github.com/ChristopherVR/ooxml/commit/ca13944ffbfd0efd82510d8ef122ba93481e4f1c))
- **docx:** Tell the others of a list that could not be shared ([b5fea2d](https://github.com/ChristopherVR/ooxml/commit/b5fea2d3f689a3665965e3328b9023a0529edeef))
- **docx:** Tell who joins that their changes were replaced ([5d301d6](https://github.com/ChristopherVR/ooxml/commit/5d301d6930f0eb8f7b993a0964e0795daa57d807))
- **docx:** Give new links in comments the Hyperlink style ([96ec34b](https://github.com/ChristopherVR/ooxml/commit/96ec34b4f28120e68eec4cfd2cbc07408dcc4e8b))
- **docx:** Read x, + and - in form number pictures ([56748e9](https://github.com/ChristopherVR/ooxml/commit/56748e970c6f66baad5883a2f85779d41d7cd74d))
- **docx:** Read bookmarks in calculations of filled forms ([1f30fe3](https://github.com/ChristopherVR/ooxml/commit/1f30fe3709dbac8b1b1e6991fe52324209a490c9))
- **docx:** Delete empty comment parts, let personal data be saved ([1d1fcd0](https://github.com/ChristopherVR/ooxml/commit/1d1fcd0652abec4a5001407329421ab3a471e39d))
- **docx:** Fix accessibility findings inside text boxes ([e0da0d6](https://github.com/ChristopherVR/ooxml/commit/e0da0d6a9912923945c6fe5f305dfde4bb94af69))
- **docx:** Draw normal text in equations in its own font ([ad81e76](https://github.com/ChristopherVR/ooxml/commit/ad81e7644728a8c71677010c2c8bddc87cd980b6))
- **docx:** Draw several switches in one legacy EQ field ([031b2a9](https://github.com/ChristopherVR/ooxml/commit/031b2a9526e0077d2e75fab6a171d8a4cbcf9450))
- **opc:** Sign and verify with ECDSA keys ([25634c7](https://github.com/ChristopherVR/ooxml/commit/25634c7527b6b00b179d7059ebb8cdcde96533d9))
- **docx:** Offer Sign on signature lines in headers and footers ([7d1377a](https://github.com/ChristopherVR/ooxml/commit/7d1377ae1ef0c1050b0dc07df1c5325776a0690b))
- **docx:** Draw linked pictures where the host allows it ([4d11692](https://github.com/ChristopherVR/ooxml/commit/4d11692f5edae39c1e67ce5e703b56bb8b032b89))
- **xlsx:** Edit the formula that turns icon rules on ([1cc18b1](https://github.com/ChristopherVR/ooxml/commit/1cc18b14c851a6a7986e7024e4ff6b17492d1e8c))
- **xlsx:** Turn synchronous scrolling off and reset window positions ([1dcfc1b](https://github.com/ChristopherVR/ooxml/commit/1dcfc1b7202fe3545bcd25f3ee006f1dca9d6bf3))
- **xlsx:** Print pictures and charts inside groups in the pdf export ([1aa9f3f](https://github.com/ChristopherVR/ooxml/commit/1aa9f3f633d1f51d3f703afe9d6429c3ebf1dc78))
- **email:** Print mail columns side by side and rtf borders ([10f13f6](https://github.com/ChristopherVR/ooxml/commit/10f13f6f5f74e1251a9cfdb3f6a454b8c6f19f3c))
- **xlsx:** Keep turned shapes and connectors in opendocument files ([8ceba04](https://github.com/ChristopherVR/ooxml/commit/8ceba049839f7601a80e937ea9056ca33b768218))
- **visio:** Name and protect shapes from the Developer tab ([b0db64f](https://github.com/ChristopherVR/ooxml/commit/b0db64fed20605a33c33c82cebf6ba2d51171753))
- **visio:** Format the text being edited from the Text dialog ([976125f](https://github.com/ChristopherVR/ooxml/commit/976125f3e4a5d87d9dac8e6330ab28bac0b173eb))
- **visio:** Type over page, group and link cells in the ShapeSheet ([b346c86](https://github.com/ChristopherVR/ooxml/commit/b346c867acf8340dbb5cb6312584bcda6b332d7d))
- **visio:** Save a drawing as PDF/A ([4fc836f](https://github.com/ChristopherVR/ooxml/commit/4fc836fd4d19f2c2be1ab7064b02542b2b8c24a4))
- **pptx:** Draw equations in the headless PDF export ([217a407](https://github.com/ChristopherVR/ooxml/commit/217a407960e8ac29ed3b8660c065d614915db418))
- **pptx:** Merge and split table cells in the object model ([9b3460d](https://github.com/ChristopherVR/ooxml/commit/9b3460d4b7f708bb43cdd185791775ee913cc921))
- **pptx:** Group and ungroup shapes in the object model ([ca4c33b](https://github.com/ChristopherVR/ooxml/commit/ca4c33babb98b80ac1cadc60905cde3ec757690a))
- **pptx:** Add hyperlinks to the object model and a tool for words ([2345225](https://github.com/ChristopherVR/ooxml/commit/23452258fa6846ec180ed7b5ed5ee0b1b6c4b516))
- **pptx:** Duplicate the whole selection with its connectors ([9006434](https://github.com/ChristopherVR/ooxml/commit/900643474cced711230002f38db5e4acbc8b2871))
- **pptx:** Add theme steps to table background and sample everywhere ([52e92ef](https://github.com/ChristopherVR/ooxml/commit/52e92ef5407e5277f203f0cef69d6122b336e081))
- **pptx:** Draw equations in presenter and printed notes ([f272b80](https://github.com/ChristopherVR/ooxml/commit/f272b807d9cfed66b5ba2a18c5ab6a864ea95450))
- **pptx:** Edit how a picture tiles or stretches in its frame ([beb8492](https://github.com/ChristopherVR/ooxml/commit/beb849281c5e7e77383afa3df1575fd206868ea3))
- **pptx:** Set table paragraph spacing and indents in the pane ([93f4b74](https://github.com/ChristopherVR/ooxml/commit/93f4b74d926490a69153463bb44d2acfbc1864d5))

### Bug Fixes

- **docx:** Keep a number in place between right-to-left runs ([12472be](https://github.com/ChristopherVR/ooxml/commit/12472bee1f003aa11a51c6603e82be347b84d376))
- **drawingml:** Keep a chart when the EMF converter loads slowly ([327cd48](https://github.com/ChristopherVR/ooxml/commit/327cd4875a5aa55b6c48af6422f8551e0a91820b))
- **ui:** Check a picture address and a gradient before css paints them ([7396538](https://github.com/ChristopherVR/ooxml/commit/73965388975bc6fef291dc6ae0c2b2bcf27a7b60))
- **ui:** Keep each style value inside its own declaration ([5c248f9](https://github.com/ChristopherVR/ooxml/commit/5c248f9dfaff72ebbdbfde0886d1c734d2c2b697))
- **collab:** Take only plain values from a shared document ([b8caea5](https://github.com/ChristopherVR/ooxml/commit/b8caea5934418f30a47dd5ca184841be23489636))
- **ui:** Write only numbers into the size and turn of an element ([96575ef](https://github.com/ChristopherVR/ooxml/commit/96575ef2e6e1bef7148dcafee40be4e3869a335f))
- **color:** Read a vml colour that has a palette index behind it ([c192270](https://github.com/ChristopherVR/ooxml/commit/c192270259a61dd7182d568c3941bdba06ac5e5c))
- **opc:** Accept a space before the encoding of a data url ([92fda1b](https://github.com/ChristopherVR/ooxml/commit/92fda1b0b69bb7a060c39e1a6db6b03609cf8dd6))
- **collab:** Keep what a reader left out of a shared value in the room ([45564d2](https://github.com/ChristopherVR/ooxml/commit/45564d29c0d7f67d107e429a3bedbefee6587f47))
- **units:** Export the number check that the style writers use ([ef75412](https://github.com/ChristopherVR/ooxml/commit/ef75412d6cff6c2deec8e006cb118418e8e51f03))
- **color:** Write and read a css address without brackets ([9e20843](https://github.com/ChristopherVR/ooxml/commit/9e208432b49830700f9b4e06a9c30b82192e9de4))
- **chart:** Paint only the pictures that a chart model holds ([cb0cab8](https://github.com/ChristopherVR/ooxml/commit/cb0cab8cd8a51fbd69b7c637fbf169a88f0ebc28))
- **collab:** Read a room in which one text cannot be followed ([ccb6135](https://github.com/ChristopherVR/ooxml/commit/ccb6135f2aea8c6b872a6a3567821fe1328caf44))
- **pptx:** Check each picture address of a diagram ([fd8674d](https://github.com/ChristopherVR/ooxml/commit/fd8674d966ff9d8c5fb3304de867c4d504691338))
- **pptx:** Save an object and its copy as two objects ([c55b486](https://github.com/ChristopherVR/ooxml/commit/c55b4866f996fdbdffc37663e3b7028f8ea10494))
- **docx:** Name the RTF margin record before writing a side ([082454e](https://github.com/ChristopherVR/ooxml/commit/082454e24c1b92b8f0b6a2b2031a3066d6867011))
- **diagram:** Keep SmartArt runs and compositions inside the frame ([75f4b9a](https://github.com/ChristopherVR/ooxml/commit/75f4b9a896ac768445d35475333f89dbb5ddf37c))
- **diagram:** Give way only where a SmartArt rule says so ([a262dfe](https://github.com/ChristopherVR/ooxml/commit/a262dfe93d15c1cdbf91b0a8f695c6c3e2cf083c))
- **docx:** Take only a true flag for edited links of a co-author ([99fc7df](https://github.com/ChristopherVR/ooxml/commit/99fc7df0e0b0cd2cfc07a18f536595b5ab512079))
- **docx:** Check the table widths a co-author wrote ([9dfce07](https://github.com/ChristopherVR/ooxml/commit/9dfce0766a45a3e0fc78ae94deacaca8e3894d84))
- **docx:** Keep AutoFit columns under a wider merged cell ([7753fec](https://github.com/ChristopherVR/ooxml/commit/7753fecdc31b26a3718ef2a63eeaae9796a343a8))
- **pptx:** Show the layout of a slide a co-author adds or changes ([3add6c0](https://github.com/ChristopherVR/ooxml/commit/3add6c0b0b7638c51ed5a4f01516b9d88c278321))
- **xlsx:** Keep the link of PivotTable rules on save ([5b2b7ff](https://github.com/ChristopherVR/ooxml/commit/5b2b7ff25f9a694c3e05b630dee3954c26101a9b))
- **xlsx:** Read a room that holds an item that is no object ([9ee202e](https://github.com/ChristopherVR/ooxml/commit/9ee202e1f349b77674afcd5659a9f735cfc839e2))
- **docx:** Keep a cell's text when the field around it is not merged ([242706e](https://github.com/ChristopherVR/ooxml/commit/242706e8e430a9d673f12f94591cf3302c554398))
- **docx:** Check a co-author's shape before it is drawn ([d67ae0d](https://github.com/ChristopherVR/ooxml/commit/d67ae0dd3cd360e95c17651f8ca5f6d7c90ec2ff))
- **docx:** Share list levels that start above 32767 ([fdbea4d](https://github.com/ChristopherVR/ooxml/commit/fdbea4dcadee28334ebde590c757fe0439b953ad))
- **docx:** Read the revisions of pending controls once ([9c49930](https://github.com/ChristopherVR/ooxml/commit/9c49930e00328e8234a13d4792da8ddfd08295fe))
- **docx:** Keep comment links out of tracked changes and controls ([83db03e](https://github.com/ChristopherVR/ooxml/commit/83db03ee5a1bfa1b6e5f06445b966437c30886e5))
- **docx:** Install a room's lists at once and say when one is not shared ([82f599a](https://github.com/ChristopherVR/ooxml/commit/82f599aafaffa92697752650a07a73367bb7e3ab))
- **docx:** Keep both lists that got one number in a shared document ([200feb2](https://github.com/ChristopherVR/ooxml/commit/200feb2a6c58aaefb3ff6e2d40f8062479119275))
- **docx:** Give the headings of a shared document one list for everybody ([65de857](https://github.com/ChristopherVR/ooxml/commit/65de85714fe576733914a2bece60c509e90c1a1b))
- **visio:** Keep all an org chart position holds when its type changes ([b19608e](https://github.com/ChristopherVR/ooxml/commit/b19608e4221df6f79cb881ed90d08607fac590cb))
- **visio:** Keep outside connectors when ungrouping a turned group ([a05c184](https://github.com/ChristopherVR/ooxml/commit/a05c184995728c0a9bd82208c5daf90a6238491f))
- **visio:** Do not offer to group lines without height or width ([31274ea](https://github.com/ChristopherVR/ooxml/commit/31274eaa35bf53417afab7bb0ad63e5e645172db))
- **visio:** Follow the documented arguments and errors in rule functions ([eb80b45](https://github.com/ChristopherVR/ooxml/commit/eb80b45558cbe9ffb72500e70382d29a87d90332))
- **diagram:** Measure turned SmartArt labels where they stand ([1e1a4d7](https://github.com/ChristopherVR/ooxml/commit/1e1a4d753a0380a1c032db26c73242eead812526))
- **diagram:** Save the own frame of a SmartArt label in Word and Excel ([4f96017](https://github.com/ChristopherVR/ooxml/commit/4f960173881a11efaef2454e2ff2c2b3542209bb))
- **pptx:** Keep SmartArt labels in place when converting to shapes ([c75777a](https://github.com/ChristopherVR/ooxml/commit/c75777ad02d88362af3cd03dc22e3ff5ab6d4c89))
- **diagram:** Bound the constraint work of one SmartArt layout node ([d874916](https://github.com/ChristopherVR/ooxml/commit/d874916e16a677b71c774a5093570c75ef61bc7d))
- **diagram:** Colour SmartArt panels from the diagram and its theme ([3a2eb61](https://github.com/ChristopherVR/ooxml/commit/3a2eb61ee07a540cd81ee1486a23730c56668cb3))
- **docx:** Check a co-author's picture before it is drawn ([9a4d805](https://github.com/ChristopherVR/ooxml/commit/9a4d805523480ef7c2ee23a0ecce51387c22230e))
- **docx:** Give a list made in a room an id nobody else draws ([d4042ff](https://github.com/ChristopherVR/ooxml/commit/d4042ff447f07198b56d30e406809da17c14b30f))
- **docx:** Number a built-in list style that is applied in a room ([bc99c1f](https://github.com/ChristopherVR/ooxml/commit/bc99c1f8c9d62a78f22055fe6550a1e5e479c5ea))
- **docx:** Survive shared values that JSON cannot hold ([43dad4c](https://github.com/ChristopherVR/ooxml/commit/43dad4cf1e448a135d4e5aa6447696eb02895004))
- **docx:** Keep a shared list's definition in the key of its entry ([b60885f](https://github.com/ChristopherVR/ooxml/commit/b60885ff7d294cd97758dc781b2b983e441e995e))
- **pptx:** Leave a shared slide's background to its layout ([f6cf0f2](https://github.com/ChristopherVR/ooxml/commit/f6cf0f22e1fc2841a66f2bb1e09925945916a4b8))
- **pptx:** Write a new picture once, however often a deck is saved ([ae69d26](https://github.com/ChristopherVR/ooxml/commit/ae69d266ac404859994a53c75a8c22acd06b5119))
- **pptx:** Give a table its own markup back after an undone edit ([44d5449](https://github.com/ChristopherVR/ooxml/commit/44d5449810039c204143a60ff7ee020c2284a26a))
- **pptx:** Keep an equation pasted into the speaker notes ([c3fff0e](https://github.com/ChristopherVR/ooxml/commit/c3fff0ec5af8df8e88fc7423a2a1b018eb72c064))
- **xlsx:** Keep what each peer has when an older room is upgraded ([01fb5a1](https://github.com/ChristopherVR/ooxml/commit/01fb5a1f0f8f0f965e4a4a8c4a215daf9ab65a23))
- **xlsx:** Leave slicer entries a peer does not draw in the room ([16905c7](https://github.com/ChristopherVR/ooxml/commit/16905c731c1b108ffdd5cf9e83468a0fd323ff1b))
- **xlsx:** Use the icon rules of a report when a sheet has no others ([620b285](https://github.com/ChristopherVR/ooxml/commit/620b285a109ce57d9737cb550bb57af4b4dbfc04))
- **xlsx:** Check the conditional rules a room peer writes ([e5659d2](https://github.com/ChristopherVR/ooxml/commit/e5659d2aa0e6cd2cce928aa1d4a934f59949cea5))
- **xlsx:** Bound the slicers of a room and check its names ([04ee076](https://github.com/ChristopherVR/ooxml/commit/04ee0764a3e021f7682ec8415947cda619953faf))
- **xlsx:** Tell apart two tables added at one moment on two sheets ([ce46cc8](https://github.com/ChristopherVR/ooxml/commit/ce46cc80a4d0c44056169b1412be0ec22254ee1a))
- **xlsx:** Move the panes of every window with the edit and its undo ([f938ffc](https://github.com/ChristopherVR/ooxml/commit/f938ffcc79f3edbf6166e0bd9a45ae3d44395a5f))
- **ui:** Open an Excel dialog that is still loading once ([eb21785](https://github.com/ChristopherVR/ooxml/commit/eb2178543e998362ea6d216f07b3081513a7d54a))
- **xlsx:** Keep the order of rules around those kept as read ([a63c4d3](https://github.com/ChristopherVR/ooxml/commit/a63c4d33d2296297148d2c494f912edeac836866))
- **xlsx:** Save a workbook whatever markup a room peer wrote ([0743035](https://github.com/ChristopherVR/ooxml/commit/0743035903f98893095cde049ef0302c053edde5))
- **xlsx:** Number a new slicer frame whatever ids a sheet holds ([c285f85](https://github.com/ChristopherVR/ooxml/commit/c285f85e6a8246769cd583030e8cada669a72491))
- **docx:** Give the lists of a room ids that 32 bits hold ([b9e48cd](https://github.com/ChristopherVR/ooxml/commit/b9e48cdb683626de18621bb1f5ba0cc9f1393080))
- **docx:** Save an undefined small list number as no list ([4f7f2e8](https://github.com/ChristopherVR/ooxml/commit/4f7f2e814f9f98cabb43e728ae972415e4d7d941))
- **docx:** Drop the lists a building block left behind, and say so ([bd05806](https://github.com/ChristopherVR/ooxml/commit/bd05806e9c6ce6a84e08f1e5c0854e6464e8dc4b))
- **docx:** Put a document and its lists in a new room at once ([53d3000](https://github.com/ChristopherVR/ooxml/commit/53d3000ca2b26096cf2c1cdb64e7599b01745a36))
- **docx:** Leave nothing behind when joining a room fails ([da1f829](https://github.com/ChristopherVR/ooxml/commit/da1f8290b0b1c07f951a40408c9d5c9960e14b0f))
- **docx:** Save a kept model over a file that has its lists ([cac3465](https://github.com/ChristopherVR/ooxml/commit/cac346559ef7a9c9f477fbe37791edee44df4de3))
- **docx:** Count only lists towards the most lists of a room ([4e6bd0e](https://github.com/ChristopherVR/ooxml/commit/4e6bd0eb229c9c3801504cb4d9d336161066b204))
- **docx:** Never delete from a room when starting it fails ([6a178eb](https://github.com/ChristopherVR/ooxml/commit/6a178eb025ad6014da7ac09f985116a427856bbd))
- **docx:** Know a room's list in a file saved by an older version ([0be7bd5](https://github.com/ChristopherVR/ooxml/commit/0be7bd5fb9d662aee78612912dc34fdaf439734c))
- **docx:** Save a kept list whose properties are in another order ([dde6dd2](https://github.com/ChristopherVR/ooxml/commit/dde6dd29d76fd4cc02132e30ce90c7f295d41dc2))
- **pptx:** Carry the parts of elements pasted from another file ([2f41972](https://github.com/ChristopherVR/ooxml/commit/2f41972dccd5baff811c26ebb874de660e19a00e))
- **pptx:** Check elements that come over the system clipboard ([089e0a4](https://github.com/ChristopherVR/ooxml/commit/089e0a42c1af573760857f0859613a22ed461415))
- **xlsx:** Save a workbook when a report in it cannot be laid out ([2773546](https://github.com/ChristopherVR/ooxml/commit/27735464bfaf7a6600c237ef56a35178cc1cbc94))
- **xlsx:** Check every field of a table, format or report from a room ([ecc3d86](https://github.com/ChristopherVR/ooxml/commit/ecc3d86682302be2b310d13fddc1120e1f966649))
- **xlsx:** Share the order of the rules a package keeps as read ([bf15be9](https://github.com/ChristopherVR/ooxml/commit/bf15be923236bad9e0597f874c3147ea5f949990))
- **xlsx:** Give tables of one name the same new names for everybody ([0e56cb5](https://github.com/ChristopherVR/ooxml/commit/0e56cb55c0787dfed69e0b970eda6bcb8be7a2b0))
- **xlsx:** Keep a slicer the room cannot carry beside one of its name ([2649a77](https://github.com/ChristopherVR/ooxml/commit/2649a770b6ffd4550058351af53d7322f13c9488))
- **xlsx:** Keep undo away from what a room of an older release shares ([2e9474a](https://github.com/ChristopherVR/ooxml/commit/2e9474a5baaee87b7252c4f57d6c5f0d21c7ebd8))
- **xlsx:** Open the last dialog asked for while one loads ([03d776d](https://github.com/ChristopherVR/ooxml/commit/03d776d321d38ca4a6575cc47e3908bb87b8eba8))
- **xlsx:** Keep seven internal names out of the public entry ([831ad96](https://github.com/ChristopherVR/ooxml/commit/831ad96ec8a2298f1f96d9ea1a577afc03f5b346))
- **pptx:** Save an object and its copy as two objects ([7abb923](https://github.com/ChristopherVR/ooxml/commit/7abb923d1c44bf12a2da709e8bd7072d390d00b4))
- **pptx:** Keep the background a slide was read or copied with ([6aa5c76](https://github.com/ChristopherVR/ooxml/commit/6aa5c76f285fe1cdd764d4ea61172859a8725ca8))
- **pptx:** Read a fill picture once per save and relate it once ([cff69e0](https://github.com/ChristopherVR/ooxml/commit/cff69e07d9d1b351eea865947bb286906e9d9d37))
- **docx:** Keep the bookmark ids of a text box while it is written ([01ff263](https://github.com/ChristopherVR/ooxml/commit/01ff2633922b01a2d082c2d2a313d153c6b3446d))
- **docx:** Give a list style the room's list for its second maker too ([2f8f330](https://github.com/ChristopherVR/ooxml/commit/2f8f33079bd7db78ce0ffcc2968b0cd1c6b6a2d0))
- **docx:** Tell who deleted text out of reach of a room they left ([78c5392](https://github.com/ChristopherVR/ooxml/commit/78c539295c4778e44c83ef7ac95bba1e814db728))
- **docx:** Notice every change that joining a room replaces ([29fb9dd](https://github.com/ChristopherVR/ooxml/commit/29fb9dd93629013e8a772f8a65ccaf0bbafcd60a))
- **xlsx:** Refuse a page setting named like a method of an object ([a4c8275](https://github.com/ChristopherVR/ooxml/commit/a4c82753372d1710929a2d1d6fd68f591b69a8f0))
- **xlsx:** Stamp an older room only with what somebody has ([586de1c](https://github.com/ChristopherVR/ooxml/commit/586de1cda7f7018a5a4145d459e015a1718b78f6))
- **xlsx:** Note the names of tables apart from their entries ([e86df8a](https://github.com/ChristopherVR/ooxml/commit/e86df8a4a0adcbf207df8b93d03519b5c1fb4885))
- **xlsx:** Connect a slicer only to a table with its column ([32a16e6](https://github.com/ChristopherVR/ooxml/commit/32a16e6c5fa67f3dfd08d8f2c5859254b4651d06))
- **xlsx:** Know a rule kept as read by its id in a room ([597b9bb](https://github.com/ChristopherVR/ooxml/commit/597b9bb5324301b15ed941ce85f2dbfc0b1f8030))
- **xlsx:** Leave everything else of a room as it is on undo ([ecd4282](https://github.com/ChristopherVR/ooxml/commit/ecd42827d64b7e5d68590ba8537f2256c3de333b))
- **xlsx:** Say on every save which PivotTable was left out ([a8b0266](https://github.com/ChristopherVR/ooxml/commit/a8b026664c18d36c1460d787d722061b72bdc879))
- **diagram:** Settle three SmartArt engine tests ([43efc22](https://github.com/ChristopherVR/ooxml/commit/43efc22c9782df772151088dac2992524194744a))
- **pptx:** Offer 16 more SmartArt layouts for text ([2a1bbb9](https://github.com/ChristopherVR/ooxml/commit/2a1bbb911eff67260b2fb27add6955334af065d1))
- **pptx:** Keep the formats of a chart in a shared session ([32b8db6](https://github.com/ChristopherVR/ooxml/commit/32b8db61779a0f9cb7ff864c671d61460c0131d4))
- **pptx:** Bound what a paste from another file brings along ([0984097](https://github.com/ChristopherVR/ooxml/commit/098409753e8d8a481adcf4f06ed979a13d0aabce))
- **visio:** Give each style copied from a stencil an ID of its own ([1f8e7a6](https://github.com/ChristopherVR/ooxml/commit/1f8e7a6e71733c68b173ebf1a0147c49b99a0802))
- **visio:** Tell connection points saved by name apart when editing ([898daab](https://github.com/ChristopherVR/ooxml/commit/898daabb1c8ae9d0427253cf1abd6b83cdd8ec0b))
- **text:** Keep the markup of a very long tag out of the text ([e3991c0](https://github.com/ChristopherVR/ooxml/commit/e3991c01728c2101ff12f75e6d0bdc75f859bc0d))
- **pptx:** Tell which package a slide's background picture is from ([3199433](https://github.com/ChristopherVR/ooxml/commit/3199433a5ac8efa563896d6a15880c53dd583ea6))
- **docx:** Start justified right-to-left last lines at the right ([46bd207](https://github.com/ChristopherVR/ooxml/commit/46bd2076f0c90eb6958c4d88ffbaccbeddcc4b04))
- **docx:** Paste a copied equation, with its comment ([97cae10](https://github.com/ChristopherVR/ooxml/commit/97cae105466dbf9e0a23505cb95f660a0bea4b63))
- **docx:** Leave no relationship to a deleted comment part ([3d05033](https://github.com/ChristopherVR/ooxml/commit/3d050337a3cc8b9d40902ef476e48d7727f1a57f))
- **docx:** Keep a word with an x in form number pictures ([7c77445](https://github.com/ChristopherVR/ooxml/commit/7c77445b88e1ce3e3edb3d5ae8ea9f8f5f08b230))
- **docx:** Keep the link of a linked picture that moves ([b379fad](https://github.com/ChristopherVR/ooxml/commit/b379fadf097bbd5f0930e7abcac8acd6f801d6e0))
- **math:** Keep the last row of a matrix inside its drawing ([4ee121f](https://github.com/ChristopherVR/ooxml/commit/4ee121f51e9cd53927836b1273f4ff49d1beb860))
- **email:** Keep the alignment of each bordered rtf paragraph ([6587266](https://github.com/ChristopherVR/ooxml/commit/6587266764c3fcb342aaf3100d0bb4689ad86c64))
- **xlsx:** Keep the sides of quarter-turned shapes in .ods ([3b9baa2](https://github.com/ChristopherVR/ooxml/commit/3b9baa2f4ed5bb696f4512aaa7da67004f64065c))
- **visio:** Refuse a tab stop row that names billions of stops ([b2565f1](https://github.com/ChristopherVR/ooxml/commit/b2565f142b03956d7e727c1fe55e5a7639c53b90))
- **pptx:** Turn text inside its shape in SVG and PDF exports ([dacd05a](https://github.com/ChristopherVR/ooxml/commit/dacd05acd3681283aef5caf38f86a4c37c879ce7))
- **pptx:** Save a colour chosen over a linked background picture ([8e40872](https://github.com/ChristopherVR/ooxml/commit/8e40872d454b9e7883653290743e5192f4886b81))
- **pptx:** Hold a shared room's numbers and svg colours to ranges ([884b847](https://github.com/ChristopherVR/ooxml/commit/884b847bebaa4e1e820d1480e620e35715676f5b))
- **pptx:** Leave pictures nothing shows any more out of the file ([79067ae](https://github.com/ChristopherVR/ooxml/commit/79067aee3488aadd9df1d00028b40205770d541e))
- **pptx:** Keep the shapes of a turned group in place when ungrouping ([94d7006](https://github.com/ChristopherVR/ooxml/commit/94d7006fb929fc658fe1d65f00db8fa53e77db25))
- **pptx:** Save links of groups and keep files with new links valid ([055efc8](https://github.com/ChristopherVR/ooxml/commit/055efc81d975b869a84e60240e0561328ce3d9c6))
- **pptx:** Keep a linked background picture when the theme changes ([01cad25](https://github.com/ChristopherVR/ooxml/commit/01cad25abe1e281d9b6baf38387bd2d31ee43392))
- **pptx:** Keep a deleted picture for undo when the deck is reopened ([43faa33](https://github.com/ChristopherVR/ooxml/commit/43faa3316b9d8bc66f24f653e932acc26a46f124))
- **pptx:** Keep deleted pictures in files saved from a shared deck ([a0af1bb](https://github.com/ChristopherVR/ooxml/commit/a0af1bba62cb72496349f7ae49f1d726c3fca024))

### Performance

- **core:** Keep the paint and address checks out of new workbooks ([aebab7e](https://github.com/ChristopherVR/ooxml/commit/aebab7e1bb05f201507a56528ad8f99e95a296aa))
- **chart:** Keep the chart writer out of a workbook's part list ([275045b](https://github.com/ChristopherVR/ooxml/commit/275045bfa87e06efe0643721f7bc6d46d1d1b2fe))
- **visio:** Load mixed group deletion on demand ([98b6512](https://github.com/ChristopherVR/ooxml/commit/98b6512fe630f7fb91a1368a721761166125a49d))
- **xlsx:** Cut what the shared workbook entry downloads by a third ([eed9bc6](https://github.com/ChristopherVR/ooxml/commit/eed9bc66f981e60ea01891bd49c33dbfc21b3113))
- **visio:** Load the org chart masters with the first edit using them ([1f3a6a6](https://github.com/ChristopherVR/ooxml/commit/1f3a6a675b6dac636ce7e27adcea90f532583d09))
- **docx:** Load package decryption for protected documents only ([6c3aba3](https://github.com/ChristopherVR/ooxml/commit/6c3aba3254c185fd57a53ececacef0f48d5a8875))
- **docx:** Read a protection verifier without the digests ([4541de9](https://github.com/ChristopherVR/ooxml/commit/4541de900a76d46b6b798c6b51975e92c30039c6))
- **math:** Write equation markup without the LaTeX reader ([da84c34](https://github.com/ChristopherVR/ooxml/commit/da84c345d6a9568f336a4978d618009761fc1709))
- **visio:** Hold the org chart belts of the stencil once ([02ead03](https://github.com/ChristopherVR/ooxml/commit/02ead036082f88e19a6f034ae28446cfc7263699))
- **docx:** Open a protected package from a module of its own ([9b71fc3](https://github.com/ChristopherVR/ooxml/commit/9b71fc33e79b00d8f34716d6a1428f446923aeaf))
- **docx:** Keep imports inside one bundle static ([c3202bc](https://github.com/ChristopherVR/ooxml/commit/c3202bc7127ac5cc6517fa3bb0fff4407f17c511))
- **xlsx:** Keep what a room does not need out of its download ([b4c289e](https://github.com/ChristopherVR/ooxml/commit/b4c289ea5c1a1dd2cee55648ace4f37c3d5179bc))
- **pdf:** Write PDFs without downloading the whole package area ([e147f46](https://github.com/ChristopherVR/ooxml/commit/e147f4642b1cb04ccbb8fa637e9d72847e25d2e2))
- **xlsx:** Keep small shared modules with the code they belong to ([db34e01](https://github.com/ChristopherVR/ooxml/commit/db34e01bb76035daaac609035c2ef84ef0b725ec))
- **xlsx:** Drop the translations of messages nobody shows any more ([69a40b9](https://github.com/ChristopherVR/ooxml/commit/69a40b9b26320538d8d566e1f5d56b5f4ead466e))
- **pptx:** Keep long notes out of the shipped object literals ([8cebb14](https://github.com/ChristopherVR/ooxml/commit/8cebb14d93845245383b0783f612a62d2753903d))
- **xlsx:** Drop 24 texts that nothing shows any more ([a0a2c87](https://github.com/ChristopherVR/ooxml/commit/a0a2c8787b6c82c77f5e1e4dddb70dc3156abfe5))
- **core:** Keep the SmartArt engine out of blank documents ([a03db9d](https://github.com/ChristopherVR/ooxml/commit/a03db9dc3cc1c872269fa6ba92f5f04bd359d025))
- **pptx:** Load only what the object model uses ([4952fa8](https://github.com/ChristopherVR/ooxml/commit/4952fa8cf00cc201d96651cf5c6ef478028d61b1))
- **visio:** Check signatures without loading the verifier up front ([e54315e](https://github.com/ChristopherVR/ooxml/commit/e54315e9ff5768df4503accd85108def75c99b16))
- **xlsx:** Load parts of the binary workbook reader on demand ([5baf05e](https://github.com/ChristopherVR/ooxml/commit/5baf05e630f996d1f6c5724dbc160cac0c6fb1e4))

### Refactor

- **xlsx:** Read the caches of shared slicers in one place ([7105f34](https://github.com/ChristopherVR/ooxml/commit/7105f34b1c403e9fc03dba5d89a19691e509f486))
- **docx:** Keep the painter's limits out of the public entry ([01b6919](https://github.com/ChristopherVR/ooxml/commit/01b691939aaeb5340103da2fbfeb27f9b097ee88))
- **text:** Read a css address without a repeated pattern ([1238455](https://github.com/ChristopherVR/ooxml/commit/123845519cbed94a7e29c4814eb72a612dfb0336))
- **pptx:** Name the fields that hold markup in one place ([e0b2ce1](https://github.com/ChristopherVR/ooxml/commit/e0b2ce1729c16fb1200d30610835c8e6b0f3c7ea))

### Documentation

- **xlsx:** Say that No Cell Icon over other rules is an assumption ([08593ae](https://github.com/ChristopherVR/ooxml/commit/08593aedf63584fc879d93a74d1584e1be87cfb4))

### Testing

- **diagram:** Report SmartArt words that stand outside the diagram ([69463bb](https://github.com/ChristopherVR/ooxml/commit/69463bb45234b9459f5ac7b9e0ee11a4136179da))
- **docx:** Cover a protected document whose decryption cannot load ([473efcf](https://github.com/ChristopherVR/ooxml/commit/473efcf2f68ace42da4211228eae382972590dbb))
- **pptx:** Compare the linked picture's address exactly ([aa4c1d2](https://github.com/ChristopherVR/ooxml/commit/aa4c1d24e48ff63c1ee0cd1b4973745df95513e7))
- **docx:** Put a silent server in the rooms of the tests ([0037ec1](https://github.com/ChristopherVR/ooxml/commit/0037ec1143f3f4f18f8911c9ff50b6240df35b35))
- **docx:** Correct the setup of three tests that could not pass ([beb7218](https://github.com/ChristopherVR/ooxml/commit/beb7218164fa8309ffd1babfa2b8518e4579bad2))
- **pptx:** Expect one part for a picture that a slide uses often ([6f51857](https://github.com/ChristopherVR/ooxml/commit/6f51857b6228fc8852a601ffeb90afb913bf422a))
- **xlsx:** Expect the number a typed cell holds after an undo ([59ccd0d](https://github.com/ChristopherVR/ooxml/commit/59ccd0d80cc2426b3aa1ffb4bd5157e9b6bba34a))
- **xlsx:** Send half of a character the way a room can bring one ([06b7bc0](https://github.com/ChristopherVR/ooxml/commit/06b7bc0dcdf81642513b7a4d02c97848e14a858e))
- **xlsx:** Read the file whose kept rule is numbered anew ([357839a](https://github.com/ChristopherVR/ooxml/commit/357839a35ef0b99798a7e3c419e24151b6113af5))
- **visio:** Expect a turned group of stencil shapes to be ungrouped ([c26c3f1](https://github.com/ChristopherVR/ooxml/commit/c26c3f134f7df5de6015afe0bef22c88ba80f976))
- **visio:** Compare the plain text of a shape written after a deletion ([8932b77](https://github.com/ChristopherVR/ooxml/commit/8932b7754d60d3dff40769a183b2fc663197eb93))
- **visio:** Fix the types of the new connection row tests ([100c7fc](https://github.com/ChristopherVR/ooxml/commit/100c7fc72385d7dd1e5db720188cbc2a6006516c))
- **pptx:** Compare a pasted diagram by its content ([f3b3db0](https://github.com/ChristopherVR/ooxml/commit/f3b3db0530ea1c75e93bbe1254af7b33f8bc56ea))
- **docx:** Name tiled pictures the way a document does ([d54445f](https://github.com/ChristopherVR/ooxml/commit/d54445f0fc3724287e54380b609e8121d79183b7))
- **pptx:** Undo a cell picture as the editors do ([6c354ed](https://github.com/ChristopherVR/ooxml/commit/6c354ed40e3e1b719fc9cec1ec7a2a2619b1873f))
- **docx:** Hold SmartArt gradients to gradients on the page ([13c7cf4](https://github.com/ChristopherVR/ooxml/commit/13c7cf42865f7f4a7d9ef5cab5491a111ce23b7d))

## [3.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@3.0.0) - 2026-12-23

<!-- release-notes: 3.0 -->

OOXML 3.0 is about working on real files with other people: shared documents keep more of everyone's edits, Word combines two reviewed copies, PowerPoint opens long decks for editing while they load, and Word, Excel, PowerPoint and Visio run VBA macros.

`ooxml-core` and `ooxml-ui` move to 3.0.0 because two behaviours that apps could rely on have changed; they are listed first. The other packages keep their own version numbers. The [release post](https://christophervr.github.io/ooxml/releases/3.0/) describes every change since 2.9 with pictures.

### Breaking changes

- `ooxml-core/pptx` and PowerPoint viewers: `PptxSlide.id` of an added slide no longer becomes a part path after `save()`. It stays the same while the deck is open; do not read a path from it.

### Migration

- All packages: update the OOXML packages you use together. Packages that depend on `ooxml-core` or `ooxml-ui` ask for 3.0 from their next release.

### Commits

#### Features

- **visio:** Drop picture masters and turned or connected masters ([ecf759c](https://github.com/ChristopherVR/ooxml/commit/ecf759c62e652637dfb7ef86d995a0f5d0a2a561))
- **visio:** Group and ungroup shapes with their connectors ([7b73766](https://github.com/ChristopherVR/ooxml/commit/7b73766b93cc726b4e5ab186418daf250e65aa32))
- **visio:** Reroute custom connector masters by their own transform ([c9bc171](https://github.com/ChristopherVR/ooxml/commit/c9bc1712b6bde8e1e07c8ebeeb77595dc80b699b))
- **visio:** Show and edit the ShapeSheet from a Developer tab ([5fb7b46](https://github.com/ChristopherVR/ooxml/commit/5fb7b467df41ad340e3a9413478459d6a26fefe5))
- **pptx:** Draw equations, picture fills and line ends in slide svg ([2de91e4](https://github.com/ChristopherVR/ooxml/commit/2de91e43287dc075c6dea267dcd00ff7a9e535ba))
- **pptx:** Export svg with the deck's styles, charts and fields ([0bfdd13](https://github.com/ChristopherVR/ooxml/commit/0bfdd13615dfcf3fc8cd97ac3f0bbf2e5f558682))
- **automation:** Report what the svg export tools leave out ([6d13120](https://github.com/ChristopherVR/ooxml/commit/6d13120d3ef6dc0c700a27528507cba1c3da73b8))
- **pptx:** Add Convert to SmartArt to the Home tab ([0250a32](https://github.com/ChristopherVR/ooxml/commit/0250a327b00cfd76079292da26dbac068f7be1c2))
- **pptx:** Draw, erase and size tables, and save table effects ([eea49f5](https://github.com/ChristopherVR/ooxml/commit/eea49f5f5c255a4aa88ecd749b5e5fccd0667d1a))
- **pdf:** Join files by copying their pages ([15365cb](https://github.com/ChristopherVR/ooxml/commit/15365cb04e7c362dcd603dfbd27ba3c5ac28633d))
- **pptx:** Export a presentation file to PDF in one call ([def0c60](https://github.com/ChristopherVR/ooxml/commit/def0c6009bfc8a8d0ead3e07712c7a8ac30ff7c7))
- **email:** Read outlook meetings, rtf pictures and signed mail ([83c2642](https://github.com/ChristopherVR/ooxml/commit/83c2642cd1730e80c3b77d758285ca28ac9c6501))
- **email:** Add attached files to the pdf on request ([31794e1](https://github.com/ChristopherVR/ooxml/commit/31794e1c8930aa4b53ba043c16a729a882b0ca0e))
- **docx:** Stop the PDF layout at a page limit ([31aa718](https://github.com/ChristopherVR/ooxml/commit/31aa718f06b2c125ffb175b5a7cdf89926d62941))
- **docx:** Tell a caller of each page and slide before it is drawn ([d2f62e9](https://github.com/ChristopherVR/ooxml/commit/d2f62e97d6773d98f24482a0ae3994e36a831176))
- **xlsx:** Freeze the visible rows and columns of a scrolled window ([1e3cbfa](https://github.com/ChristopherVR/ooxml/commit/1e3cbfa30adef1b51568ac613ce330fbc8a9eb27))
- **xlsx:** Carry basic shapes and sheet passwords in ods files ([f05a12f](https://github.com/ChristopherVR/ooxml/commit/f05a12feaea1a8c2070f913b95c25b341e741e6d))
- **xlsx:** Edit shared formula cells and use links in xlsb copies ([efd1dd5](https://github.com/ChristopherVR/ooxml/commit/efd1dd5bfb9714edbea080a5a863e061aec84290))
- **chart:** Split stacks and turn secondary axis pairs in place ([16b03eb](https://github.com/ChristopherVR/ooxml/commit/16b03ebdf0f5002def48775ffee4fac5d5d72eac))
- **xlsx:** Draw category levels and match repeated captions in PivotCharts ([f94c876](https://github.com/ChristopherVR/ooxml/commit/f94c876403267b9496df2c36ffa06d9adbbf07f1))
- **pptx:** Save edited stretch and tile of a loaded picture fill ([ca108e3](https://github.com/ChristopherVR/ooxml/commit/ca108e35b37bc583ea7b3517a9f848db7fbc30ed))
- **diagram:** Draw bent hierarchy lines in SmartArt previews ([2519aef](https://github.com/ChristopherVR/ooxml/commit/2519aef6b90bf78a4eb70fd9ed615d12c3304dbb))
- **visio:** Write edits into BOUND limits and SETATREF targets ([5c9a074](https://github.com/ChristopherVR/ooxml/commit/5c9a074fad015209550bd10842c6647f873466e3))
- **visio:** Lay out stencil lines of several paths beside their run ([0be14da](https://github.com/ChristopherVR/ooxml/commit/0be14daa737574ef2fdab95597e810942272e9bf))
- **visio:** Apply category rules to list and container members ([61adc0a](https://github.com/ChristopherVR/ooxml/commit/61adc0a5110007c657d2aac2f08a0047b0f4bc33))
- **visio:** Check more of a drawing's own validation rules ([59345d4](https://github.com/ChristopherVR/ooxml/commit/59345d49d52ad003e3813b65820480849d96257b))
- **visio:** Keep more effects and OpenType fonts in PDF export ([120acf4](https://github.com/ChristopherVR/ooxml/commit/120acf4e21a4a4fb4a50dda3cdd3d387c69f4840))
- **visio:** Delete groups and ungroup turned ones with straight lines ([fb1aa0a](https://github.com/ChristopherVR/ooxml/commit/fb1aa0a0a39fc78c610ef8abf167a835c3a04894))
- **pptx:** Show what a save could not keep ([1025968](https://github.com/ChristopherVR/ooxml/commit/102596803b7c8e426ab437be4f2109c9564ee07a))
- **docx:** Inspect collapsed headings and more hidden text ([9b898ab](https://github.com/ChristopherVR/ooxml/commit/9b898ab06b3ff5ccc44c1bee5cabf81875265b3b))
- **docx:** Item comments and gallery control settings ([2372a86](https://github.com/ChristopherVR/ooxml/commit/2372a86d33a3d369a33c9329a6ab9d709f51869b))
- **docx:** Exceptions for people and style choice in protection ([85af452](https://github.com/ChristopherVR/ooxml/commit/85af452898763ab90468a4a11173d92692cb50b9))
- **xlsx:** Apply table criteria and colour sorts in sheet views ([da7c30a](https://github.com/ChristopherVR/ooxml/commit/da7c30a568176568ec82c9ac3a1f1fe71bcea03f))
- **xlsx:** Let the host keep the user's custom lists ([bdaa7fa](https://github.com/ChristopherVR/ooxml/commit/bdaa7faa17b491378f65fd3733ad26d543453442))
- **xlsx:** Print cell icons, sparklines and picture outlines ([42658b7](https://github.com/ChristopherVR/ooxml/commit/42658b71d9d4b1a95f8d3783be10a80daa9b4830))
- **xlsx:** Say why another workbook's macro does not run ([cc32574](https://github.com/ChristopherVR/ooxml/commit/cc32574d5e8dd0b1441878a7ce6e222890b57065))
- **docx:** Follow index styles, bookmarks and letter ranges ([2d35a4f](https://github.com/ChristopherVR/ooxml/commit/2d35a4fdc9554c4726a1c6dd974a7fc95d54b59e))
- **pptx:** Add table line, margin, adjustment and custom xml tools ([99c5365](https://github.com/ChristopherVR/ooxml/commit/99c5365c71e2b2f13f317ba4a00f0e9fa0a5b3e3))
- **pptx:** Add a headless object model for scripts ([416710f](https://github.com/ChristopherVR/ooxml/commit/416710f711aba3a3254b5826374e0d113aa2dac4))
- **docx:** Show altChunk content in place, read only ([af27be1](https://github.com/ChristopherVR/ooxml/commit/af27be1794ab3292cfbfe7f51874444479174e21))
- **docx:** Run form field macros and read more calculations ([e1ccef4](https://github.com/ChristopherVR/ooxml/commit/e1ccef4ccd3520057d8fa1e901ec667b85e787d0))
- **docx:** Draw the documented switches of EQ fields ([2aa3fb4](https://github.com/ChristopherVR/ooxml/commit/2aa3fb420fb9d6881125758995758039965f5a1d))
- **docx:** Import RTF changes, bookmarks and table formatting ([2dfb12a](https://github.com/ChristopherVR/ooxml/commit/2dfb12a0131fb845a31333286693fcdf913371da))
- **math:** Edit equations with mixed run formatting ([d7f0b97](https://github.com/ChristopherVR/ooxml/commit/d7f0b9796ec0ddfc7a1e5bdb4db850cd8e87f2e4))
- **docx:** Show altChunk content in headers, notes and text boxes ([a319d34](https://github.com/ChristopherVR/ooxml/commit/a319d34e14beede19da55780fd75bc79955bb8f8))
- **docx:** Set the lock on quick style set switching ([252e81a](https://github.com/ChristopherVR/ooxml/commit/252e81a411b878c0d4598397342b3acbef0ab426))
- **xlsx:** Keep a connection for data a host app loaded ([db3c6e0](https://github.com/ChristopherVR/ooxml/commit/db3c6e08c5758211b3e37949d27b9635577cc56f))
- **xlsx:** Replace macro assignments of other workbooks ([bed2b09](https://github.com/ChristopherVR/ooxml/commit/bed2b09081e6574a5fe6a2987d879a108dbfffe5))
- **xlsx:** Draw linked pictures when the host allows it ([8a82092](https://github.com/ChristopherVR/ooxml/commit/8a8209217725c329790812bd4d15ef07a87e51e2))
- **xlsx:** Keep text formatting of shapes in OpenDocument files ([c695b42](https://github.com/ChristopherVR/ooxml/commit/c695b42b4a80b90d56725a2c303a59ef61177f91))
- **xlsx:** Save merged cells in Excel binary workbook copies ([39a5f8d](https://github.com/ChristopherVR/ooxml/commit/39a5f8d6a29da9e663e2960f2c740182ab8c7a47))
- **docx:** Show pictures and tables in comments ([8450636](https://github.com/ChristopherVR/ooxml/commit/84506365150908a51bd397dc6d6398b489eb1838))
- **docx:** Name embedded files and controls without a picture ([8961bdb](https://github.com/ChristopherVR/ooxml/commit/8961bdb246fef6570b33c599466c6010440733db))
- **docx:** Cut a VML picture fill to the outline of its shape ([3643573](https://github.com/ChristopherVR/ooxml/commit/36435739f6e08cde4efc435ecaf5a3246df8f0a8))
- **docx:** Update included text and pictures from host files ([da736c9](https://github.com/ChristopherVR/ooxml/commit/da736c9fa0694536af2c4a9b820ad5f1d1ee6fe4))
- **docx:** Convert PDF shapes cut by a polygon clip ([e8fcdbe](https://github.com/ChristopherVR/ooxml/commit/e8fcdbe510ff2d616e05de4239ea640d44cfc915))
- **docx:** Convert notes that hold charts, shapes and floats ([cbb42fb](https://github.com/ChristopherVR/ooxml/commit/cbb42fbdea1b1a9be5d4426ff29a93201d698f24))
- **vba:** Type to a row and call UserForm_Initialize again ([f34108d](https://github.com/ChristopherVR/ooxml/commit/f34108df205d229fbb21caa992d1d06f7801a645))
- **email:** List the dates a series changes and further events ([7396f4e](https://github.com/ChristopherVR/ooxml/commit/7396f4eb9a7422577284bb7e99592f8de94ef176))
- **visio:** Type text, colours and Shape Data into the ShapeSheet window ([34cdd29](https://github.com/ChristopherVR/ooxml/commit/34cdd29f9ae419bf2afda0a076ca5520c763fe83))
- **visio:** Grow a page with connectors for an imported org chart ([83e1ec6](https://github.com/ChristopherVR/ooxml/commit/83e1ec616e2c81ed16d8b3386ddd3fcd52adfe85))
- **visio:** Format the selected part of a text while editing it ([bcbc90c](https://github.com/ChristopherVR/ooxml/commit/bcbc90cbaf639c9411faf1eba3858c4817039d3e))
- **visio:** Merge comments one by one in a shared drawing ([85d3d3f](https://github.com/ChristopherVR/ooxml/commit/85d3d3f28e2d24d5071803cefd7d87a767fbec1a))
- **xlsx:** Edit pivots with a timeline and date filter on a field ([dbeb5b5](https://github.com/ChristopherVR/ooxml/commit/dbeb5b5eff4ca271e2e806baf61fe69707d05507))
- **xlsx:** Refresh combination PivotCharts without cached data ([c582f2a](https://github.com/ChristopherVR/ooxml/commit/c582f2a42d6756b317fdee024029d88c70e98a4b))
- **ui:** Draw straight SmartArt connectors in Word and Excel previews ([80e8b57](https://github.com/ChristopherVR/ooxml/commit/80e8b57396a787fba57280e7f763b9da1248d9a2))
- **chart:** Find map regions by name in the chart's culture ([2a12109](https://github.com/ChristopherVR/ooxml/commit/2a12109a745379631c2879537f7477c038b722e0))
- **pptx:** Keep the chart series order live in a shared session ([7a1f356](https://github.com/ChristopherVR/ooxml/commit/7a1f356b8d70419d6a310bc70b561413ce2746ad))
- **docx:** Insert building blocks with their pictures and notes ([2b6063f](https://github.com/ChristopherVR/ooxml/commit/2b6063f6b97c60eb50247593134b1d38e3e8b94f))
- **xml:** Merge a version that edits, adds and moves items at once ([fa4cba9](https://github.com/ChristopherVR/ooxml/commit/fa4cba9b8b06be6c9aca90bf36332684be245cc7))
- **pptx:** Draw effects, columns and picture bullets in the deck svg ([3547975](https://github.com/ChristopherVR/ooxml/commit/3547975a426ff02e4556b9b628b7c32892e46fb4))
- **pptx:** Paint clrRepl of effect dags and report the rest ([f49a213](https://github.com/ChristopherVR/ooxml/commit/f49a21383da35bc2731ef048e13685b783ea1355))
- **pptx:** Set the behaviour attributes of an effect from code ([05c9296](https://github.com/ChristopherVR/ooxml/commit/05c9296e45a968c44087195b855c6f7e48204d00))
- **pptx:** Print slides with the deck's context and pictures ([acf5138](https://github.com/ChristopherVR/ooxml/commit/acf5138c1e71d10cb456989f2dcf40939e4f1e6b))
- **pptx:** Say whether an svg warning is missing or approximated ([edc85bb](https://github.com/ChristopherVR/ooxml/commit/edc85bb175582ebcb42cff3d75563d24b5a766ee))
- **docx:** Add table rows while others edit the table too ([f37675c](https://github.com/ChristopherVR/ooxml/commit/f37675cadd65d329edf5d09e936fcf4317377bfd))
- **docx:** Share headers, footers and page setup entry by entry ([3339447](https://github.com/ChristopherVR/ooxml/commit/33394479331ff6d73dbc94bf3b250fb337a15bc9))
- **docx:** Combine two reviewed copies of a document ([8798698](https://github.com/ChristopherVR/ooxml/commit/87986983fd7186445c7d65c83726ca651ac3d29b))
- **docx:** Add combine to the review tab ([45f5bdc](https://github.com/ChristopherVR/ooxml/commit/45f5bdc99a029c45e6acbfbadeeefee92f467ee5))
- **docx:** Check a document for accessibility problems ([a3f15a4](https://github.com/ChristopherVR/ooxml/commit/a3f15a41e71fdbd9dd4eb90097c772f72c57fc66))
- **docx:** Keep fields in text pasted from word ([1c1e1b3](https://github.com/ChristopherVR/ooxml/commit/1c1e1b3e0f9d377b2bcdf9d057ee4b0897af20d7))
- **docx:** Alt text for charts and SmartArt, and mark as decorative ([11d65b6](https://github.com/ChristopherVR/ooxml/commit/11d65b6e75b7c5007fa9efb0c8bdce764d4d3a5b))
- **docx:** Check headers, notes and text boxes for accessibility ([6968465](https://github.com/ChristopherVR/ooxml/commit/69684659756a53ea37fd1ee6dc05d81b44b4ffb5))
- **docx:** Combine changes in moved passages and one-sided columns ([a83050f](https://github.com/ChristopherVR/ooxml/commit/a83050f7be6901af60b62a0d09550cf027bc9a6b))
- **docx:** Mark matches and delete lines in comments with pictures ([618d43d](https://github.com/ChristopherVR/ooxml/commit/618d43dfeaea3fc2d65ed220e820dbdeda721c3b))
- **docx:** Draw and erase table lines across several cells ([2ebd52d](https://github.com/ChristopherVR/ooxml/commit/2ebd52d5bdbc964ad36be7e558cd8218223fbf8d))
- **docx:** Remove picture backgrounds and compress every story ([ca064b3](https://github.com/ChristopherVR/ooxml/commit/ca064b31d422e9eca2b98b2a0b3cee9808478e6f))
- **drawingml:** Edit WordArt gradients, theme colors and handles ([c662b22](https://github.com/ChristopherVR/ooxml/commit/c662b22ae4b91b7abeede73e15a44cbddfe04918))
- **ui:** Add ribbon layout and proofing dialogs ([99665d8](https://github.com/ChristopherVR/ooxml/commit/99665d87c5542c4cfa8e09af16fadac539d62319))
- **docx:** Customize the ribbon, proof, hide ink, share and close ([a8680e5](https://github.com/ChristopherVR/ooxml/commit/a8680e52fa48bdd277f90e046bb76985027c11cb))
- **xlsx:** Customize ribbon tabs and groups ([bfb1cc7](https://github.com/ChristopherVR/ooxml/commit/bfb1cc76a7c3a10e7c8a9e0f27e9e7a712f9896d))
- **pptx:** Customize ribbon tabs, proof and hide ink ([213720c](https://github.com/ChristopherVR/ooxml/commit/213720c8ca9f4c5ae6193ae240466d093905887b))
- **pptx:** Let a host edit slides while the rest of a deck parses ([dd899c4](https://github.com/ChristopherVR/ooxml/commit/dd899c4fbaaf98a6afa4114d267c44b6bdae82a5))
- **ui:** Open a long deck for editing while the rest parses ([f067804](https://github.com/ChristopherVR/ooxml/commit/f067804ad268a676fa90b755e221f2b2f4fb7236))
- **pptx:** Hand a host the deck outline and let it rescue slides ([d61a327](https://github.com/ChristopherVR/ooxml/commit/d61a32742712b7b81c3ad72789c3af01a5469356))
- **drawingml:** Give solid WordArt fills a theme colour ([55e39a0](https://github.com/ChristopherVR/ooxml/commit/55e39a0112f4c11851ce446281e4b2c23e44e5c6))
- **docx:** Format comments and edit comments with links ([1fff2b1](https://github.com/ChristopherVR/ooxml/commit/1fff2b1bea603155522ea6dd8b39538f9520e628))
- **pptx:** Move and add objects in Notes Page view ([6519316](https://github.com/ChristopherVR/ooxml/commit/65193167e0a381eef707f354714f8f38e55faa9e))
- **pptx:** Add gradient variations to Table Design > Shading ([9bb8314](https://github.com/ChristopherVR/ooxml/commit/9bb8314ea9f695360daaa26173e9bcb55e53ed97))
- **pptx:** Keep bold and coloured words in Convert to SmartArt ([13950db](https://github.com/ChristopherVR/ooxml/commit/13950dba2024942a7fcc701f83b1ad75247222f7))
- **pptx:** Take GIF, WebP and BMP files in Change Picture ([10566b8](https://github.com/ChristopherVR/ooxml/commit/10566b81a283030b616ae15aa9221ec7b3019f59))
- **docx:** Move bookmarks in headers and notes with their text ([d1ee97e](https://github.com/ChristopherVR/ooxml/commit/d1ee97e7b6b7a5066e3403fd5caa6da352f8f430))
- **xlsx:** Draw the outline and shadow of linked pictures ([86a42f0](https://github.com/ChristopherVR/ooxml/commit/86a42f0101ef7e89989c9a08e64586db8c3d3b4d))
- **docx:** Order mixed-direction text by the full Unicode rules ([dbf82e8](https://github.com/ChristopherVR/ooxml/commit/dbf82e8b4f73a6bb773d79cdac93e8ccb182fc57))
- **pptx:** Carry on a paragraph's format when Enter starts a new one ([e708e3a](https://github.com/ChristopherVR/ooxml/commit/e708e3a2f08f80fb53e58fb4608137c6a42e7ced))
- **xlsx:** Apply 2010 icon filters and two sort levels per column ([08915a1](https://github.com/ChristopherVR/ooxml/commit/08915a1b152e334bc1f038a039b8d5144fe1398c))
- **xlsx:** Let slicers and timelines follow a shared report ([7f42090](https://github.com/ChristopherVR/ooxml/commit/7f4209002eca32959c9895697c332f591eefa49c))
- **i18n:** Add japanese and korean to the shared strings ([8aec1d5](https://github.com/ChristopherVR/ooxml/commit/8aec1d54881b413c50f87fbeb0aa7dd3dc47d924))
- **xlsx:** Add japanese and korean ([d1d2f89](https://github.com/ChristopherVR/ooxml/commit/d1d2f89299bccc8fb3b88b9645ab133ec205b8e4))
- **docx:** Add japanese and korean ([a5e2876](https://github.com/ChristopherVR/ooxml/commit/a5e2876266610a8a20f654ba4c4d6214e62bc327))
- Give new files and new slides an identity of their own ([6bd78f2](https://github.com/ChristopherVR/ooxml/commit/6bd78f2904ba49a3900fb3b4dd7b40696e22cba0))

#### Bug Fixes

- **visio:** Keep collaborators' shapes when someone undoes an edit ([f71a816](https://github.com/ChristopherVR/ooxml/commit/f71a81635b296776d58ac011bdeca740c73b4723))
- **visio:** Keep shared drawings whole when people undo or remove ([b4f6099](https://github.com/ChristopherVR/ooxml/commit/b4f609938bc2a72047045912041fc147d3973bb2))
- **visio:** Keep groups and instance members when repairing a room ([8d3df29](https://github.com/ChristopherVR/ooxml/commit/8d3df29ab8467880faa57c563d1696f45d2df2bc))
- **visio:** Keep a drawing editable after dropping a multi-shape master ([f000dc3](https://github.com/ChristopherVR/ooxml/commit/f000dc3d5edc5c1949f324a12ef21cf6677ced2b))
- **visio:** Keep shapes in place when others regroup them ([8910d21](https://github.com/ChristopherVR/ooxml/commit/8910d21bc52a5b01aab7113c9c85a6172a18cbda))
- **visio:** Do not undo in a room that takes no writes ([7145931](https://github.com/ChristopherVR/ooxml/commit/71459313d95cea666c40896419476cc94e2209bc))
- **visio:** Type over ShapeSheet cells of groups and pictures ([18a3ae9](https://github.com/ChristopherVR/ooxml/commit/18a3ae9414745e16c70fc0457bb3037cad3fe167))
- **visio:** Rebuild stale connector cells instead of refusing edits ([6c3366e](https://github.com/ChristopherVR/ooxml/commit/6c3366eedde2a9fda2b5f4e3d372164a81d12b1a))
- **visio:** Say plainly when code fails to load and fetch it again ([31e0cc3](https://github.com/ChristopherVR/ooxml/commit/31e0cc30e1737e71e690e8bed2e2163557fb6a33))
- **visio:** Name the formula, not a stencil, as what guards a cell ([d0febac](https://github.com/ChristopherVR/ooxml/commit/d0febac8712e11504b24e0ca1ecc47ebc7379366))
- **visio:** Keep shapes and connectors editable after shared regrouping ([3a2a669](https://github.com/ChristopherVR/ooxml/commit/3a2a66914f03b4815368a9901d5024f6b145d125))
- **visio:** Leave fetching failed code again to the browser ([0f7422b](https://github.com/ChristopherVR/ooxml/commit/0f7422b6f3f759e7e29347e7c110638de5d60770))
- **pptx:** Keep every person's edits in a shared presentation ([3f5c89e](https://github.com/ChristopherVR/ooxml/commit/3f5c89ef1b0e27b1261df79c54b0ee61ddb814f9))
- **pptx:** Merge groups, long text and tables in shared presentations ([d5c329f](https://github.com/ChristopherVR/ooxml/commit/d5c329f81242f02d3c754402b389221b710fce1e))
- **pptx:** Give back the original slides after a gallery preview ([ea7306e](https://github.com/ChristopherVR/ooxml/commit/ea7306edc507dca2cecf0172847ac0ea86c701b1))
- **pptx:** Keep letters typed beside the same letters in a merge ([7f1066f](https://github.com/ChristopherVR/ooxml/commit/7f1066fe56909afe25d5a9ac4f5daee23614284b))
- **pptx:** Keep collaborators' edits made between two moves on undo ([a813a1b](https://github.com/ChristopherVR/ooxml/commit/a813a1b437fb5f6a2125df74a63ea67c87e374bf))
- **pptx:** Format only the paragraphs being edited ([a0d2f4d](https://github.com/ChristopherVR/ooxml/commit/a0d2f4da1198acd826b1b0cd235bd841ab2354c9))
- **pptx:** Count numbered lists again after merging shared text ([48c8514](https://github.com/ChristopherVR/ooxml/commit/48c851491413789fcf02536b5fb64c643d3dca4d))
- **pptx:** Keep shared cells with their column when columns change ([e47024b](https://github.com/ChristopherVR/ooxml/commit/e47024bd54871e60e320b52ebe5e5b16367acaf4))
- **pptx:** Keep shared edits out of Design gallery previews ([d9fc017](https://github.com/ChristopherVR/ooxml/commit/d9fc01706b46bfe51879856e405997d55130b602))
- **pptx:** Keep paragraphs whole when shared text is merged ([341bbde](https://github.com/ChristopherVR/ooxml/commit/341bbde549aeead8811012c9813ee76a58cde923))
- **pptx:** Match shared rows and columns before merging cells ([267dd74](https://github.com/ChristopherVR/ooxml/commit/267dd749d127b250274add1bd38ba689c6793da6))
- **pptx:** Settle shared table lines once and grow rows for their text ([adadcf1](https://github.com/ChristopherVR/ooxml/commit/adadcf10389d7437a124955d8c2ee144ba3d17ca))
- **pptx:** Bound slide svg work and allow only plain paint values ([1292d79](https://github.com/ChristopherVR/ooxml/commit/1292d7981bbbdb3348227d8d462fe194ee69a755))
- **pptx:** Draw no diagonal cell line without a colour ([b342bf4](https://github.com/ChristopherVR/ooxml/commit/b342bf4373874662629bbfcd2a933c9af353f556))
- **pptx:** Report 3-d smartart only when its scene is not flat ([971d96a](https://github.com/ChristopherVR/ooxml/commit/971d96a29bf3a4bc77c1b0f80a583c7f6ba6a74a))
- **pptx:** Write complete notes and handout masters ([a1f5780](https://github.com/ChristopherVR/ooxml/commit/a1f57806b6212defd9e834b22e068f5738dce9a0))
- **pptx:** Keep formatted cell text when a table line is drawn ([b74faeb](https://github.com/ChristopherVR/ooxml/commit/b74faeb0f0d676b77d23f26ff635b1cb113f48f2))
- **pptx:** Never save the effects of removed elements ([2f97d38](https://github.com/ChristopherVR/ooxml/commit/2f97d38a96ee3cd159a1cbea2988c8a255b23a1c))
- **pptx:** Keep notes formatting through an edit ([70b03a7](https://github.com/ChristopherVR/ooxml/commit/70b03a7b4092af4aba06d9dbef685e47d3a958d1))
- **pptx:** Drop animation targets of removed shapes on save ([74266aa](https://github.com/ChristopherVR/ooxml/commit/74266aa4dd55a17d59376e879607bf9a4be75d43))
- **pptx:** Keep the default notes master's picture locks ([6c23be8](https://github.com/ChristopherVR/ooxml/commit/6c23be8ba19d8cdb5894a8098d0780907f528f7b))
- **pptx:** Keep both cells' text formatting when erasing a line ([248a192](https://github.com/ChristopherVR/ooxml/commit/248a1929c43ac19154417a62b2fac44c9eec4d29))
- **pdf:** Bound damaged files and keep layers, names and numbers ([2d280a9](https://github.com/ChristopherVR/ooxml/commit/2d280a9bb6ecfb903dd06f42d1693ba00cbc935b))
- **email:** Bound attached files and list what is not shown ([a3dd5d6](https://github.com/ChristopherVR/ooxml/commit/a3dd5d66ff6332a091d7b79ed211815cbcc1f499))
- **pdf:** Measure a link address before reading it ([e4401fb](https://github.com/ChristopherVR/ooxml/commit/e4401fb62f21bf2cae7609f558e85c373c7dce87))
- **docx:** Bound the spaces an OpenDocument text expands to ([b32ebd2](https://github.com/ChristopherVR/ooxml/commit/b32ebd28ab1b17d7b0b987dccb152e4de2fef9a1))
- **email:** Count what attached files draw on every page ([1dd47f5](https://github.com/ChristopherVR/ooxml/commit/1dd47f5cfe446967fb79d15b2ccb9da230a4fc7c))
- **docx:** End an editable range where the file ends it ([368f147](https://github.com/ChristopherVR/ooxml/commit/368f14707a64e40dc7351d54224c05c09784c07c))
- **docx:** Give two copies of a moved paragraph ids of their own ([73e4772](https://github.com/ChristopherVR/ooxml/commit/73e4772d78105d06174e7f18625c106f00ffa1b3))
- **docx:** Save editable ranges as the editor showed them ([68369a5](https://github.com/ChristopherVR/ooxml/commit/68369a584a20f8cdee7ef923bbfea4bc88b11ea7))
- **docx:** Keep column ranges closed when table cells change ([f562fba](https://github.com/ChristopherVR/ooxml/commit/f562fbae806fe8d660f33f41c80f8972b64f7f90))
- **docx:** Save a viewer's copy with duplicate paragraph ids ([d70e09e](https://github.com/ChristopherVR/ooxml/commit/d70e09e4055e70686835232ab3a1ce7d69eb3780))
- **visio:** Keep a connector path that its route did not draw ([e513812](https://github.com/ChristopherVR/ooxml/commit/e51381277c34b1a7d6c58cac81fd1314e64f24ce))
- **visio:** Say what helps when code keeps failing to load ([a6fbd7d](https://github.com/ChristopherVR/ooxml/commit/a6fbd7d73a81a37f64ff16c01a475eb4427351cd))
- **visio:** Repair connectors beside sharing and only where needed ([338b4a4](https://github.com/ChristopherVR/ooxml/commit/338b4a469433a15c13560e95e13c437b4497a4bb))
- **visio:** Mend a connector when only its angle records the edit ([cdc75d7](https://github.com/ChristopherVR/ooxml/commit/cdc75d743199394ce11f9f56f8b558a5d083cd8e))
- **text:** Split no word when breaking words is off ([b939db3](https://github.com/ChristopherVR/ooxml/commit/b939db3ad30b8978572e70dd4bc2c9485b05ad18))
- **pptx:** Bound overlapping table spans in SVG and PDF export ([75440e5](https://github.com/ChristopherVR/ooxml/commit/75440e5d089e448cb86b314fd541e558d4966257))
- **pptx:** Refuse parts that do not start with markup ([816f109](https://github.com/ChristopherVR/ooxml/commit/816f109a08fc9121ea9507913f9675adeeef2ecb))
- **docx:** Bound the field and comment text of OpenDocument files ([29a0fab](https://github.com/ChristopherVR/ooxml/commit/29a0fab9602ae35ef28449633c0e57f85bd04775))
- **email:** Count tags behind any start and first pages once ([e0de250](https://github.com/ChristopherVR/ooxml/commit/e0de250c67fa8bcc6056814550cea2774df097af))
- **pptx:** Open decks whose stored custom data is not XML ([84a2e32](https://github.com/ChristopherVR/ooxml/commit/84a2e3229e4889fb18cb4854f56b4625acaa7e5e))
- **docx:** Check what a peer puts in notes, comments and objects ([3cfb34c](https://github.com/ChristopherVR/ooxml/commit/3cfb34caf2c697cc0afdb563eeb83650033547a6))
- **docx:** Keep answered comments and other headers on undo ([b538e1d](https://github.com/ChristopherVR/ooxml/commit/b538e1d3bc7f8c719a75277217e867278f6edbae))
- **docx:** Leave out comment records of a room that are none ([a60b7eb](https://github.com/ChristopherVR/ooxml/commit/a60b7eb7043d09749d2710adfa6b849b443ff216))
- **docx:** Save notes with bad paragraph and table values of a peer ([8f3acde](https://github.com/ChristopherVR/ooxml/commit/8f3acdeb6d2de5fe3453738c520dde3906533973))
- **docx:** Keep what each person did last in a step session ([cbc308b](https://github.com/ChristopherVR/ooxml/commit/cbc308b6916a5efd95fd1ed0c62d2fc432493ba7))
- **docx:** Keep a tracked change whose date a save refuses ([9946b4c](https://github.com/ChristopherVR/ooxml/commit/9946b4c0edd84d2c012fa17df9a6f01e20c6a3d7))
- **docx:** Ignore made-up entry names in shared list steps ([373d0d9](https://github.com/ChristopherVR/ooxml/commit/373d0d904dc0081982cb82cd2b7406b19d20c0d0))
- **pptx:** Keep effects whose trigger shape was deleted ([1ce671b](https://github.com/ChristopherVR/ooxml/commit/1ce671bfb964451e4221bb1aa5b289df3f82d8b7))
- **pptx:** Leave the notes part alone when notes are unchanged ([f792b7e](https://github.com/ChristopherVR/ooxml/commit/f792b7e842c8cea70f70da3b4703ee77b7faf05a))
- **pptx:** Play only effects on what is on the slide ([8842a31](https://github.com/ChristopherVR/ooxml/commit/8842a31a7cbff3a353e3eb24607d222bb609804a))
- **pptx:** Match equal paragraphs before similar ones ([cf74a33](https://github.com/ChristopherVR/ooxml/commit/cf74a33af6eef9b423d28bc96846499aa3ca7302))
- **pptx:** Keep the shared table when an edit has no sure place ([07215ad](https://github.com/ChristopherVR/ooxml/commit/07215adc864de2d2bd95077e88f2d71fa3e142ae))
- **pptx:** Mirror table style outlines in right-to-left tables ([d023dbf](https://github.com/ChristopherVR/ooxml/commit/d023dbf4ebbaac28914a2c5996d02529adb9a68c))
- **pptx:** Keep refused text colours and equations readable in exports ([18b6da0](https://github.com/ChristopherVR/ooxml/commit/18b6da07b0d5c1ce8bc9616b0613c5bf83c952af))
- **docx:** Draw nested table previews from co-authors as text only ([12d96c2](https://github.com/ChristopherVR/ooxml/commit/12d96c2c82b7fe6913e6b6360ed747c59bafbc3d))
- **xlsx:** Solve calculated items of several fields in excel's order ([bb50b46](https://github.com/ChristopherVR/ooxml/commit/bb50b467283c3595f6ff6a48200f9d6fcd8f8937))
- **xlsx:** Read ods opacity without a backtracking pattern ([9d6ff42](https://github.com/ChristopherVR/ooxml/commit/9d6ff428e934ba496fc12833b92aac108d7437a8))
- **xlsx:** Share the start of frozen panes in its own entry ([3febafc](https://github.com/ChristopherVR/ooxml/commit/3febafc97a2a5d640b577d52a42cbf5d81a2800a))
- **xlsx:** Bound the passes of alternating calculated items ([4cd40eb](https://github.com/ChristopherVR/ooxml/commit/4cd40eb70331eb42a5e8fda97a4e02c85df3ba13))
- **xlsx:** Let the ods password digest decide over the short hash ([dd43de1](https://github.com/ChristopherVR/ooxml/commit/dd43de175a7f94b705a9ccd4abc32d17facaf08a))
- **xlsx:** Keep the start of frozen panes on the sheet ([7b2fb50](https://github.com/ChristopherVR/ooxml/commit/7b2fb5054ca50d601464b38488155bc11dce80f4))
- **docx:** Bound the names and addresses that OpenDocument runs repeat ([62c4156](https://github.com/ChristopherVR/ooxml/commit/62c41568c449939e59cdc2ba26d3c866e74bdffe))
- **pptx:** Read a part after several byte order marks ([66a79e3](https://github.com/ChristopherVR/ooxml/commit/66a79e36b022577354697cf1b2ef24a21e5a8c8d))
- **pptx:** Open a deck without an optional part that is refused ([6c1ab3f](https://github.com/ChristopherVR/ooxml/commit/6c1ab3f404171bf9dbc32066ed52c8b3d5de5561))
- **pptx:** Claim cleared chart settings in the neutral save ([ed433c1](https://github.com/ChristopherVR/ooxml/commit/ed433c1510136ed9fed0c6b8dd7c4f1df867827b))
- **chart:** Rejoin a split group beside a loaded twin ([d4e3e0f](https://github.com/ChristopherVR/ooxml/commit/d4e3e0ff2a269d00029ce57154b98c31ba065617))
- **pptx:** Keep chart data in the order joined groups are saved ([308f193](https://github.com/ChristopherVR/ooxml/commit/308f193a07804a27407c8fa082e193be7b6eccba))
- **pptx:** Save undone and changed picture fills after a first save ([cf935db](https://github.com/ChristopherVR/ooxml/commit/cf935dbc8a28f2ec4ffeb6c1326fb15ffd8480a8))
- **pptx:** Know a notes part by its path when it is unchanged ([d299896](https://github.com/ChristopherVR/ooxml/commit/d29989628a67b66f68bbc12886e9c423b204c7d0))
- **pptx:** Tell once about animations that lost their trigger ([23f1723](https://github.com/ChristopherVR/ooxml/commit/23f172364e480bd619db6a9a824665e2a6718256))
- **pptx:** Keep the whole timing tree when a save paints animations ([569a53f](https://github.com/ChristopherVR/ooxml/commit/569a53f5d51e949e3a6bc90142f536802bc8c608))
- **pptx:** Play what follows a deleted effect as the saved file does ([7cc765b](https://github.com/ChristopherVR/ooxml/commit/7cc765b4ec1587f463c48d1c5c2ba08bc14646bc))
- **xlsx:** Finish the frozen pane and calculated item limits ([4ab3b5d](https://github.com/ChristopherVR/ooxml/commit/4ab3b5dee45d91b1b5bdff5e063ffcf0d7263202))
- **visio:** Narrow the ends of a glued line ([35576e6](https://github.com/ChristopherVR/ooxml/commit/35576e68950adb14be1662ff6b18880cb06750fd))
- **visio:** Name the real reason a PDF leaves a font out ([ce63835](https://github.com/ChristopherVR/ooxml/commit/ce63835957845f045485ad4fa163e39a7eba156e))
- **visio:** Keep a group when comments or data name its members ([3137c8d](https://github.com/ChristopherVR/ooxml/commit/3137c8d67453280be676f4b433ee4bdadd4b3c36))
- **visio:** Ask only the limits of values an edit changes ([dac543e](https://github.com/ChristopherVR/ooxml/commit/dac543efd6838d14490c0010502acb6b012437b8))
- **visio:** Honour locks a group member takes from its master ([ba74517](https://github.com/ChristopherVR/ooxml/commit/ba74517a7bdfd0010ec306c0684a5d45c22ba7ca))
- **visio:** Embed an OpenType font by its tag, not by its tables ([e76cc08](https://github.com/ChristopherVR/ooxml/commit/e76cc08b31da55d58f55f050a234e9bf3bff33a0))
- **visio:** Write gradients in PDFs with the caller's colours and opacity ([eb83104](https://github.com/ChristopherVR/ooxml/commit/eb83104fb56c623c59b0d0c6586eee31f8716467))
- **visio:** Read the layer of a group member from the page only ([945efe6](https://github.com/ChristopherVR/ooxml/commit/945efe62a487179e5757aafb1d5a122b01654ca6))
- **visio:** Keep a comment on another page from blocking a deletion ([9065f95](https://github.com/ChristopherVR/ooxml/commit/9065f9545dcaf95b2197035491baa4d2e74eb93e))
- **visio:** Keep a stencil shape that comments, data or formulas name ([02917ea](https://github.com/ChristopherVR/ooxml/commit/02917ea90fe1ec8e9779053b5b1b5a4e025d3773))
- **pptx:** Save new notes and comments beside an unread part ([8825b52](https://github.com/ChristopherVR/ooxml/commit/8825b52a5249153ae51decf1196971ce80acefdb))
- **pptx:** Keep threaded comments named like legacy ones ([44648b2](https://github.com/ChristopherVR/ooxml/commit/44648b239b6addaa545ab834549d8b9842223f90))
- **pptx:** Repeat a lost trigger warning until it is read ([4a9e7dd](https://github.com/ChristopherVR/ooxml/commit/4a9e7dd1b5c309f7927e98b366d689bb1c0f57f9))
- **docx:** Keep a comment and bookmark on one of two moved copies ([4ec9c0f](https://github.com/ChristopherVR/ooxml/commit/4ec9c0f513d790084d7d73930d959b7e0083679d))
- **docx:** Read the anchor basis of a moved copy safely ([100fd0d](https://github.com/ChristopherVR/ooxml/commit/100fd0d858cefd82d40f5b71c3fb4ca37ea6e274))
- **docx:** Keep removed exceptions closed and undo within protection ([55c214a](https://github.com/ChristopherVR/ooxml/commit/55c214ad648c040f2dbe8157292616a663412d53))
- **docx:** Keep fields that reach outside a document out of pastes ([bd5a618](https://github.com/ChristopherVR/ooxml/commit/bd5a6180072a3f6a61f4df1f85cfd8b3c9395c83))
- **xlsx:** Bound custom lists and report unprinted sparklines ([0454141](https://github.com/ChristopherVR/ooxml/commit/0454141418bad6227421d4140e66a1ec09b1a062))
- **visio:** Delete the comments and data links of a deleted shape ([2afda2a](https://github.com/ChristopherVR/ooxml/commit/2afda2abb4226da8f19a1bef3796073fab8c5f97))
- **pdf:** Report a widened blur whose spread cannot be drawn ([9da8593](https://github.com/ChristopherVR/ooxml/commit/9da85933c2c7ecf7924f444db5c14bac73521ab8))
- **docx:** Count LISTNUM through header, footer and text boxes ([3655dcd](https://github.com/ChristopherVR/ooxml/commit/3655dcdb1ec88aad005894dcb73f109b7fca94ca))
- **opc:** Copy a custom xml part that another owner still uses ([5cbeb24](https://github.com/ChristopherVR/ooxml/commit/5cbeb24dd83432278435b5554353bc55d51cf251))
- **automation:** Keep a slide's custom xml and cell lines whole ([c4a689b](https://github.com/ChristopherVR/ooxml/commit/c4a689bf8bb845827019dc5967e868b625aa3fb1))
- **automation:** Never let an old object reach a new shape or slide ([9af6795](https://github.com/ChristopherVR/ooxml/commit/9af6795a9ec6471e6db67d86216411b8845d73e7))
- **docx:** Split a typed date and time in linear time ([cee9d2f](https://github.com/ChristopherVR/ooxml/commit/cee9d2f9bb5af41b15c9021bd7a52fec460fc6d0))
- **math:** Show equations with bold math styles in Linear ([ef675bc](https://github.com/ChristopherVR/ooxml/commit/ef675bccfa01f1e1524b5f03c10e2c515f6ea84f))
- **docx:** Close the review findings on imported content and forms ([4185603](https://github.com/ChristopherVR/ooxml/commit/418560364b4426eaa4e203d583ba40f824414820))
- **docx:** Bound every copy of imported content and read bad escapes ([a65b06c](https://github.com/ChristopherVR/ooxml/commit/a65b06cd9dd9f467639386bf11a0af920209c7e6))
- **docx:** Draw shared field, picture and border values as text ([67b3317](https://github.com/ChristopherVR/ooxml/commit/67b331722b258ab5e1b15f07cf8317243d194c16))
- **automation:** Keep fields, shape ids and strict custom xml whole ([ae16351](https://github.com/ChristopherVR/ooxml/commit/ae163518cd72b5b3f1477af8f790123603e6b38b))
- **docx:** Keep a widened exception through undo in protection ([e2b4ffa](https://github.com/ChristopherVR/ooxml/commit/e2b4ffa424623afc115102bf85ce45a22ed22bd3))
- **docx:** Keep a new section's header when the next one changes ([bcff5c1](https://github.com/ChristopherVR/ooxml/commit/bcff5c1a55b5b46b4729b5eb087008f945f34503))
- **xlsx:** Hand back custom lists the editor does not offer ([ef48f12](https://github.com/ChristopherVR/ooxml/commit/ef48f121b9062563b99ec54382c8dacdac405dd1))
- **xlsx:** Import the cell range type from its own module ([3636f07](https://github.com/ChristopherVR/ooxml/commit/3636f072fcdc890e61f15cef2e01db66d92d6347))
- **pptx:** Name table edges the same way in every border command ([cd239e5](https://github.com/ChristopherVR/ooxml/commit/cd239e5588a94e8311bf7f1569d6815fb434ea8e))
- **docx:** Show imported content where saving leaves it in a story ([71ffaf8](https://github.com/ChristopherVR/ooxml/commit/71ffaf80d7d8d02d40321863a182ee8c9ecac2b1))
- **pptx:** Show a repeated save loss when it is in another place ([92d47c4](https://github.com/ChristopherVR/ooxml/commit/92d47c41ed6346e9791bd2371980a4247e58f500))
- **docx:** Bound included files and keep the host paragraph ([bcd97c5](https://github.com/ChristopherVR/ooxml/commit/bcd97c5bb903aae619f9e0c8ae7a40486180dd5b))
- **docx:** Name what an equation's formatting may hold ([dcfa78c](https://github.com/ChristopherVR/ooxml/commit/dcfa78cf71dcc82568c1c44787365e5b0c3e61db))
- **pptx:** Show a save loss again when it comes back ([363b375](https://github.com/ChristopherVR/ooxml/commit/363b375a6f2eb9f62876bbc467740e7c260fe295))
- **docx:** Charge included content by what it holds ([fe4aaf7](https://github.com/ChristopherVR/ooxml/commit/fe4aaf7f11b55ec1055fbe8be07b85829c6c5c9f))
- **docx:** Keep picture paragraphs of comments through stale edits ([63d1543](https://github.com/ChristopherVR/ooxml/commit/63d15431f6a9aad671b3deca6bc7b9cfa7051b7b))
- **docx:** Export picture fills cut by several paths to PDF ([0abbb36](https://github.com/ChristopherVR/ooxml/commit/0abbb364107972ef6dfddca7541e153330b3293c))
- **docx:** Close gaps in what an equation may bring along ([280917b](https://github.com/ChristopherVR/ooxml/commit/280917bd43c1dd4682c7af72528aa313e0d31d4b))
- **docx:** Keep imported content of notes through Convert Notes ([bbc43e3](https://github.com/ChristopherVR/ooxml/commit/bbc43e38651b29d3db8f418131fd71d740e8a8c8))
- **docx:** Move a note from where the opened file holds it ([e2d0600](https://github.com/ChristopherVR/ooxml/commit/e2d0600539b2209e77b38fe297a778da93280149))
- **visio:** Keep the comments of a shape that another one replaces ([422cdef](https://github.com/ChristopherVR/ooxml/commit/422cdef4c949a8d2fa1a3c29f490a527eebd7963))
- **email:** Name the time zone of a series' single dates ([fb155fb](https://github.com/ChristopherVR/ooxml/commit/fb155fbb63012d1136c72d88a0815190f419fcfd))
- **automation:** Follow every copy of a custom xml part ([7142bf0](https://github.com/ChristopherVR/ooxml/commit/7142bf05b5ee6149481fd96be0ac2eccb7a598a7))
- **pptx:** Never write a custom show entry without its slide ([1960d9d](https://github.com/ChristopherVR/ooxml/commit/1960d9da11f173a88cc86a0ad6e830c338d51ff6))
- **docx:** Save comment markup only as the own document had it ([01d6a78](https://github.com/ChristopherVR/ooxml/commit/01d6a780777906b2d20cc1b11652de89b5bff790))
- **docx:** Save drawing markup only as the own document had it ([2a76165](https://github.com/ChristopherVR/ooxml/commit/2a7616587260d40057fb2c929e914a004f348274))
- **xlsx:** Leave a button whose saved macro copies differ alone ([301b6da](https://github.com/ChristopherVR/ooxml/commit/301b6dae08f909720c9f0e21a5e9965fa0fd799b))
- **xlsx:** Refuse linked picture addresses with a password ([f6bb4a9](https://github.com/ChristopherVR/ooxml/commit/f6bb4a98b2570403886dce687be5fc26e59e0ced))
- **xlsx:** Refresh the other pivots when one cannot be refreshed ([95047fd](https://github.com/ChristopherVR/ooxml/commit/95047fdfdad002d90e5dbf9b5db6de8d33bbb32e))
- **pptx:** Order joined chart series before the workbook is rebased ([01b4f0d](https://github.com/ChristopherVR/ooxml/commit/01b4f0d8ebd4bf0f1910b17008db9c2ff3ca3fff))
- **pptx:** Give back the fill a shape inherits when an edit is undone ([ff2ef48](https://github.com/ChristopherVR/ooxml/commit/ff2ef480f910e58482c062205e1cc2e235631e22))
- **pptx:** Never swap chart series saved over other groups ([ef28320](https://github.com/ChristopherVR/ooxml/commit/ef28320bf8f9ef61335a584fb37ee1fb44c7970d))
- **pptx:** Keep a layout's picture out of slides of older clients ([733ca76](https://github.com/ChristopherVR/ooxml/commit/733ca76e95ec3314d1b3fe5654d82a7c95a8bf5e))
- **xlsx:** Keep the format of captionless pivot chart series ([d6050ec](https://github.com/ChristopherVR/ooxml/commit/d6050ec6dfed3ff099b351c725c14d855bd211fe))
- **drawingml:** Compare a repeated connection point once ([c3c6eb3](https://github.com/ChristopherVR/ooxml/commit/c3c6eb3c11c7314a124a99b2b821fe4c61bc28e5))
- **pptx:** Mark the inherited picture check as an override ([e531f10](https://github.com/ChristopherVR/ooxml/commit/e531f10e599497e154cdd4dc7fa50b619575ad29))
- **chart:** List every map row that has no place on the map ([bd35792](https://github.com/ChristopherVR/ooxml/commit/bd35792fc911217e99747e36c9f0743b6517b23b))
- **visio:** Forget the comments of a room when their part goes ([a1f1784](https://github.com/ChristopherVR/ooxml/commit/a1f17847644bba095fa6be212687f99dd1b2e999))
- **visio:** Store typed text and its format as one undo step ([ebb6682](https://github.com/ChristopherVR/ooxml/commit/ebb668244c504547b7f4cf5b836814cdc1c3897b))
- **docx:** Make copies of building blocks independent ([1332ca6](https://github.com/ChristopherVR/ooxml/commit/1332ca62ee7ae517723b72c0b8daebde56e4f358))
- **docx:** Save the list of a building block with it ([e585e47](https://github.com/ChristopherVR/ooxml/commit/e585e47357ee32ef0f10294366f73a806c2e710d))
- **xml:** Ask when a merge could double or misplace an item ([49453e9](https://github.com/ChristopherVR/ooxml/commit/49453e916f7274b758636073fce30ee66c3fb0af))
- **xml:** Keep added blocks whole and ask less in merges ([144d9c2](https://github.com/ChristopherVR/ooxml/commit/144d9c206f30ae58e53b718042e5eb0e62afa0e8))
- **xml:** Judge shifted items by their text in merges ([17e5caf](https://github.com/ChristopherVR/ooxml/commit/17e5caf5b2c80c178fcc3f04f6cdcf89b22c3f4b))
- **xlsx:** Keep unshared pivots as they are while sharing ([8e5b0e1](https://github.com/ChristopherVR/ooxml/commit/8e5b0e1f354631243dc3fd6a22439006d62de1a9))
- **docx:** Check the equations of a shared document before saving ([aff9742](https://github.com/ChristopherVR/ooxml/commit/aff97428e69e4684737147db133b177bf132c0d9))
- **pptx:** Read the pt transform type of animation behaviours ([2fd6841](https://github.com/ChristopherVR/ooxml/commit/2fd6841e6ccc88b7ac619a7d56e3f79554f87d3d))
- **pptx:** Write a schema value for the behaviour transform type ([04c2c6a](https://github.com/ChristopherVR/ooxml/commit/04c2c6a7882097dc58913b7d0e42394257cc4870))
- **pptx:** Keep typing beside blank rows and report moved rows ([c091cd9](https://github.com/ChristopherVR/ooxml/commit/c091cd9a7064dab4305767760e167683a36ef3aa))
- **pptx:** Write a master edit back once it was undone after a save ([c8e18aa](https://github.com/ChristopherVR/ooxml/commit/c8e18aa5656ea99bae3a1c8a781a791bb2c47ee0))
- **pptx:** Keep the id of a new slide over every save ([5fc0267](https://github.com/ChristopherVR/ooxml/commit/5fc0267b55ee29a2e293f37a9805dc2692e146ba))
- **pptx:** Repeat unread save warnings about slides left as they are ([e0acdaf](https://github.com/ChristopherVR/ooxml/commit/e0acdafcb332d994e06480d910049397976e57ea))
- **pptx:** Remove an undone notes or handout master background ([9aedeb6](https://github.com/ChristopherVR/ooxml/commit/9aedeb66e8b9bfa1671ef1069be7e063e4877873))
- **pptx:** Bring a deleted slide back whole after a save ([021c1cb](https://github.com/ChristopherVR/ooxml/commit/021c1cbae1a156063730f5112a8f8f920e2aea01))
- **pptx:** Keep slide parts and warnings over master commands ([ceb55cb](https://github.com/ChristopherVR/ooxml/commit/ceb55cb0868ada47b1b0b8cf1236cd92c086fe2e))
- **pptx:** Give the editor's slide what a save sets on its copy ([6594ca0](https://github.com/ChristopherVR/ooxml/commit/6594ca0ba1bfb289fbf8a90589913ccd0d410ccf))
- **pptx:** Continue with the slides that a layout command returns ([7dd0c09](https://github.com/ChristopherVR/ooxml/commit/7dd0c09439d2d996dcf8d0b311096048a59cd929))
- **docx:** Read revision dates in linear time in every tracked change ([e888295](https://github.com/ChristopherVR/ooxml/commit/e888295e9b3eebd55954c90b6a93e863fbb18b48))
- **docx:** Leave out a shared picture whose size is not a length ([5c6b8e4](https://github.com/ChristopherVR/ooxml/commit/5c6b8e434406c75a5737866761865f3d57631cf2))
- **docx:** Keep tracked formatting whose author has a long name ([6f40a34](https://github.com/ChristopherVR/ooxml/commit/6f40a342edf1ec5bc16afd6c8ea72ad4b59dd5f7))
- **docx:** Leave out only the bad bookmarks of a shared paragraph ([9b11beb](https://github.com/ChristopherVR/ooxml/commit/9b11bebca154b15a22b77eb368c341ef8f15f729))
- **docx:** Type the ribbon action ids as a list that is not empty ([aecce41](https://github.com/ChristopherVR/ooxml/commit/aecce414cdd49027d440086e83d67e7609cecb69))
- **docx:** Share the text of a header once for every section ([80eb437](https://github.com/ChristopherVR/ooxml/commit/80eb437bd222a25586d8378e98d715874da5ff58))
- **docx:** Refer a new section to no part outside the package ([80261ad](https://github.com/ChristopherVR/ooxml/commit/80261ad7fbcac22dd520be32b2ab6d09e5e48fbb))
- **docx:** Check the body a co-author's editor sends ([fe84646](https://github.com/ChristopherVR/ooxml/commit/fe84646e71431e90d18186fe17a3aacf2c86bd9d))
- **docx:** Keep the shared list code within the library's target ([e7ab91d](https://github.com/ChristopherVR/ooxml/commit/e7ab91da5b1a182828ef6f4935e7278353f1d2f9))
- **docx:** Keep the text of a header another person is about to use ([f34a781](https://github.com/ChristopherVR/ooxml/commit/f34a7811e2c8ebf89babf283e267f9bfc26707de))
- **docx:** Keep long texts and deep controls of a shared document ([213ef7b](https://github.com/ChristopherVR/ooxml/commit/213ef7b98e67a8dc18af2d813494afd8c3858b9a))
- **docx:** Bound pasted field markup and keep fields inside a sentence ([0f954ab](https://github.com/ChristopherVR/ooxml/commit/0f954ab4c4cecddf58de714d5a8f2a160a1a2d69))
- **docx:** Keep every reviewer's changes to a shared insertion in combine ([5d9bda6](https://github.com/ChristopherVR/ooxml/commit/5d9bda6cf4cdfe3e6c38bbf327105dc6c4068e27))
- **docx:** Read comment anchors written between table cells and rows ([e510ead](https://github.com/ChristopherVR/ooxml/commit/e510ead7b7f499ab8a3b0a72aa3945ac4870cf6a))
- **docx:** Pair reviewed tables by column and count every lost move ([1dcc306](https://github.com/ChristopherVR/ooxml/commit/1dcc3060bcf457d367d9a73558312389b6997a6f))
- **docx:** Check comment content before the pane draws it ([d7289e5](https://github.com/ChristopherVR/ooxml/commit/d7289e586f0b1a7841309fe416b1edf805cbea3f))
- **docx:** Keep a comment whose edge row was the table's last or first ([2178901](https://github.com/ChristopherVR/ooxml/commit/2178901b13c0d8ba5da62426d644bf67b8c60c1d))
- **docx:** Paste only the result of macro button and embed fields ([d009bc7](https://github.com/ChristopherVR/ooxml/commit/d009bc753db75bf2aa4ba092eb07f597ce42b40f))
- **docx:** Format every selected match and every cell of a column ([d79d47b](https://github.com/ChristopherVR/ooxml/commit/d79d47bf5bac4f70c97713e846ca7d63a497e5ba))
- **docx:** Cap table columns and erase lines on one copy ([18896a0](https://github.com/ChristopherVR/ooxml/commit/18896a019aa6e1c00ab69c8dc3b601beda5d6dad))
- **drawingml:** Take only own multi-stop text as WordArt ([3444c63](https://github.com/ChristopherVR/ooxml/commit/3444c636cfc43ede9d538e8a484f5e679fa6806e))
- **docx:** Keep the original of a picture Word edited ([aed7c3e](https://github.com/ChristopherVR/ooxml/commit/aed7c3e772446ccb206f6565ba4dd1ee6c6639db))
- **drawingml:** Keep the colour reader free of module state ([b88db4e](https://github.com/ChristopherVR/ooxml/commit/b88db4e098c1aa2c22f979f67a4c38dfcf6caf49))
- **docx:** Keep the text of a shared equation that cannot be parsed ([42d7cc9](https://github.com/ChristopherVR/ooxml/commit/42d7cc9254c3123fd8e20775292c936b95c5a080))
- **pptx:** Report read-only marks to a host that opens slides early ([aed773c](https://github.com/ChristopherVR/ooxml/commit/aed773c331843f28fca8a0e57613c23d99d01df7))
- **pptx:** Keep theme colours between text boxes and tables ([a8dcf7e](https://github.com/ChristopherVR/ooxml/commit/a8dcf7e50279d94e9e9460be699e92073ec01a10))
- **drawingml:** Take only centred multi-stop text as WordArt ([259c988](https://github.com/ChristopherVR/ooxml/commit/259c98835a57c8aa0ab6727fd6a8c7f9e9bf0369))
- **docx:** Follow control rules when typing over several ranges ([ed6fc09](https://github.com/ChristopherVR/ooxml/commit/ed6fc097f10163b6a3311f4b6191ed73bcfa724f))
- **docx:** Keep own fields that are moved or copied in a document ([a4152de](https://github.com/ChristopherVR/ooxml/commit/a4152de2aebe8c9c372ef27494ae904ff994014e))
- **docx:** Pair merged tables when one copy only deletes cells ([fbe5f4c](https://github.com/ChristopherVR/ooxml/commit/fbe5f4c146a51fd626c56568011ed3c93a55293a))
- **docx:** Keep a comment's end after its start when its row goes ([c86e263](https://github.com/ChristopherVR/ooxml/commit/c86e26356223833c5824aacda03423107a510df0))
- **docx:** Keep the selection when a change of case is tracked ([a5579e5](https://github.com/ChristopherVR/ooxml/commit/a5579e5539c1ba4dc3e3390d5d4956e4d45a124d))
- **docx:** Reach every selected range with links, painter, exceptions ([e90b9c2](https://github.com/ChristopherVR/ooxml/commit/e90b9c25575e348b8ca11ff5520f94d45aa49dcf))
- **docx:** Track the text of an edited cell or paragraph control ([bd124fe](https://github.com/ChristopherVR/ooxml/commit/bd124fe1c07b4332de1d899088d6703d79fc4554))
- **docx:** Hold mixed control edits to forms protection and locks ([28c48d5](https://github.com/ChristopherVR/ooxml/commit/28c48d596efaff7bd2956346473767f40a61dc48))
- **docx:** Say when a content control cannot be inserted ([8121a6a](https://github.com/ChristopherVR/ooxml/commit/8121a6ab31297196e71947dac503e3bc5db5ef6f))
- **core:** Recolour WordArt without changing its font or effects ([4e4b372](https://github.com/ChristopherVR/ooxml/commit/4e4b3720d39f39b0d8465e525217bdebf2a561b2))
- **docx:** Keep the text of a header that changes sections meanwhile ([ad77c87](https://github.com/ChristopherVR/ooxml/commit/ad77c8785a72c4e67155c0a852b05f375357d8f6))
- **docx:** Check every kept markup of a shared document before saving ([ecdac23](https://github.com/ChristopherVR/ooxml/commit/ecdac23796601f188a33cfd5a9ba8d8d5f01ff00))
- **docx:** Save a shared document without a drawing that fails ([a15bdf4](https://github.com/ChristopherVR/ooxml/commit/a15bdf436e1aef4bb55b2f286caa027992485351))
- **pptx:** Keep an equation when speaker notes are edited ([7bf5bcc](https://github.com/ChristopherVR/ooxml/commit/7bf5bcc0f42e8810d8858328140690c3ea837a36))
- **pptx:** Keep a collaborator's equation markup to an equation ([4a113cb](https://github.com/ChristopherVR/ooxml/commit/4a113cbc98006bae934b02e6a307575c27972f78))
- **pptx:** Merge the objects of a notes page one by one ([e722401](https://github.com/ChristopherVR/ooxml/commit/e722401768b45d23e61af69ced113b97ef021344))
- **pptx:** Keep gradients, equations and replaced pictures right ([89e28ef](https://github.com/ChristopherVR/ooxml/commit/89e28ef66876815a6a8cd9aaa7ef37905096b423))
- **pptx:** Find the objects of a notes page again after any save ([cc74fc2](https://github.com/ChristopherVR/ooxml/commit/cc74fc2df53b17e6719820a45c6dd489d52b56c4))
- **docx:** Keep the paragraphs of WordArt edited in the dialog ([b3efcec](https://github.com/ChristopherVR/ooxml/commit/b3efcecb355999c6df9fd9211781313549f188da))
- **core:** Save the outline and shadow colour chosen for WordArt ([77c2f33](https://github.com/ChristopherVR/ooxml/commit/77c2f33a0a9f698510ba7906620520708767601e))
- **chart:** Keep far whole-column rows in place on row removal ([b176563](https://github.com/ChristopherVR/ooxml/commit/b176563499f02a8d95e91f71694da5715a749dd3))
- **pptx:** Replace the picture of a loaded picture-filled shape ([d860033](https://github.com/ChristopherVR/ooxml/commit/d860033caaa0a58aaab26ff2a47391c0589bb903))
- **pptx:** Draw and edit a bare picture tile as tiled ([725ff44](https://github.com/ChristopherVR/ooxml/commit/725ff44324fdedeba68c86d0b9f941b3a64cdc7b))
- **docx:** Keep each WordArt line its look and clear a failed preview ([6a1a80f](https://github.com/ChristopherVR/ooxml/commit/6a1a80f8f1f30d4d7fe533e5ed55e7b01d37ec1e))
- **pptx:** Merge changes made at one moment in shared decks ([246d367](https://github.com/ChristopherVR/ooxml/commit/246d3671e3a3e2fd37bece1cb98232d9afe10544))
- **pptx:** Merge each open change once and bound the edit notes ([1726528](https://github.com/ChristopherVR/ooxml/commit/172652851ac33b2045edfcc741fe44fed1d9d199))
- **pptx:** Undo shared edits from their notes and never fold notes ([c18ffbf](https://github.com/ChristopherVR/ooxml/commit/c18ffbfeb55bea86f6cc8baf40d4a0b5894d76f1))
- **pptx:** Never undo a collaborator's change and say when undo fails ([b4b0e00](https://github.com/ChristopherVR/ooxml/commit/b4b0e00e03302133d13a1d7c27c2c414aa3a0df9))
- **docx:** Keep comment links and formats exact when editing ([f322f97](https://github.com/ChristopherVR/ooxml/commit/f322f97afec9a0402cf09ed2dd3818d50296b73f))
- **docx:** Keep inexact and lost bookmarks of open stories honest ([7f19b03](https://github.com/ChristopherVR/ooxml/commit/7f19b03a467fb69573d84c78b72f2c6fab8556f6))
- **ui:** Keep file > new from saving over the old file ([3b65a76](https://github.com/ChristopherVR/ooxml/commit/3b65a767f03f8562a875a56da1929650b2499135))
- **docx:** Look for unsavable shared drawings within a time limit ([5aa7f8f](https://github.com/ChristopherVR/ooxml/commit/5aa7f8f410d52705d35c9ace09fd5fcad5f3e26d))
- **pptx:** Bind shapes pasted into a layout to the layout's own parts ([56f27b6](https://github.com/ChristopherVR/ooxml/commit/56f27b64cd7942f1b139696e012e996ce271db1d))
- **pptx:** Keep a bare picture tile an older room has no fields for ([2aa7a3a](https://github.com/ChristopherVR/ooxml/commit/2aa7a3aa5ef856df5dadd1086c557baa718116f2))
- **pptx:** Keep what others put in a row or comment when undone ([cd94aa3](https://github.com/ChristopherVR/ooxml/commit/cd94aa30a468ba9559580b5b8e74a47955ed5706))
- **pptx:** Keep each kind of content in parts of its own ([460478b](https://github.com/ChristopherVR/ooxml/commit/460478b33d3caf2bdc7510b522327423c2a41491))
- **pptx:** Change the first of two notes objects with one id ([4b5add4](https://github.com/ChristopherVR/ooxml/commit/4b5add4134d97ddc815f6cff6c060affdd47065a))
- **pptx:** Keep one notes master when slides are imported ([91fd76a](https://github.com/ChristopherVR/ooxml/commit/91fd76a20fcdd870b8664af3e7d5fb5eb1fe8700))
- **pptx:** Forget removed layout shapes when another file is loaded ([7e27bba](https://github.com/ChristopherVR/ooxml/commit/7e27bba68f3cdb4f29757207d176cdbd3c0eb8eb))
- **pptx:** Forget the shape order of a layout when another file is loaded ([21b4d9a](https://github.com/ChristopherVR/ooxml/commit/21b4d9afdbebf48aa20b7aa3388846b4dc779659))
- **text:** Order right-to-left letters outside the first plane in PDF ([f939150](https://github.com/ChristopherVR/ooxml/commit/f939150138b0d08333b547694d8d187f3cdbe8a6))
- **visio:** Say that a co-author's picture was left out ([b2467f4](https://github.com/ChristopherVR/ooxml/commit/b2467f4ea7a4534ad2272c4e33f285d6f22f76da))
- **pptx:** Save only plain links and commands from a shared session ([a3f58d4](https://github.com/ChristopherVR/ooxml/commit/a3f58d4dc08beb812c45c49f4933ced6d58189f4))
- **pptx:** Keep relationships and parts with their owner on save ([68f01b1](https://github.com/ChristopherVR/ooxml/commit/68f01b17f8cab5caae742c2f30f4ea8133201827))
- **pptx:** Take a saved new presentation as its own file ([c1a930c](https://github.com/ChristopherVR/ooxml/commit/c1a930c64b7e269447cf1809dec37b0d7c299710))
- **xlsx:** Keep pivot icon rules and tell hosts a copy is no file ([9ecef81](https://github.com/ChristopherVR/ooxml/commit/9ecef81631cbcffbe79760bc5b9cc0e87e1b3cb9))
- **xlsx:** Never reuse the identity of a slicer without its report ([7315e57](https://github.com/ChristopherVR/ooxml/commit/7315e57e64cb0c7fc5af560fd42b675df5168829))
- **pptx:** Keep the body format and indents of edited paragraphs ([33cb814](https://github.com/ChristopherVR/ooxml/commit/33cb81479fe6afb3d42569423372d73fcdbe11cd))
- **pptx:** Keep room shapes out of layouts, one record per open deck ([24893bb](https://github.com/ChristopherVR/ooxml/commit/24893bb711e865f53e366e42df8d321b647a470f))
- **pptx:** Say when a layout shape cannot be told from its twin ([eb66751](https://github.com/ChristopherVR/ooxml/commit/eb66751b740f18d077f63a21eeb497e0648ff679))
- **docx:** Keep shared headers and page setup when people edit together ([00b84ec](https://github.com/ChristopherVR/ooxml/commit/00b84ec6a1fb475513894eea52d4b0c40eb42829))
- **docx:** Keep range edges of table rows that an edit removes ([89f539b](https://github.com/ChristopherVR/ooxml/commit/89f539b2aeb3760326af8fe38bcf01e071c1969f))
- **docx:** Save tables whose row, cell and grid changes are resolved ([9c87493](https://github.com/ChristopherVR/ooxml/commit/9c874932e25fc67575b769836439c02b742ce638))
- **docx:** Name embedded objects that have no text of their own ([58e61f1](https://github.com/ChristopherVR/ooxml/commit/58e61f1bd99a49a0a9af91852763867aba26928c))
- **docx:** Recolour WordArt in place and drop an emptied 3-D format ([2c74c26](https://github.com/ChristopherVR/ooxml/commit/2c74c26b49a91bc7b55fa68dc453bfc88a9fbea5))
- **docx:** Read long link addresses and many notes in linear time ([cc39435](https://github.com/ChristopherVR/ooxml/commit/cc39435ffa706146696f4175904876918af135a7))
- **email:** Count the first run of a paragraph as the paragraph ([0da0718](https://github.com/ChristopherVR/ooxml/commit/0da071859c2cd3bfe755bf59c747f98c6e439de0))
- **xlsx:** Keep a slicer when a report comes back from an undo ([0e1819e](https://github.com/ChristopherVR/ooxml/commit/0e1819e64bf80f37ca431f99651f4ccf61fc342f))
- **xlsx:** Show rows again when an icon filter of a file is cleared ([4e056e7](https://github.com/ChristopherVR/ooxml/commit/4e056e7401fc9c4958494a1f8da70d3523f1d7b1))
- **visio:** Count the line a connector begins at as glued to it ([f3fb11f](https://github.com/ChristopherVR/ooxml/commit/f3fb11fe154f6205c6dce25beebea13db92b44df))
- **visio:** Grow a page that holds an org chart ([515e439](https://github.com/ChristopherVR/ooxml/commit/515e43999e5b578260d7b5eb68154d6ce6753139))
- **xml:** Merge words that two people typed in one item ([cf1384b](https://github.com/ChristopherVR/ooxml/commit/cf1384b64b9342a533773f23b2aee4205236b92c))
- **pptx:** Read shared edits once yjs has announced them all ([27ed3f7](https://github.com/ChristopherVR/ooxml/commit/27ed3f71325354fb43cde4a6db9a2a80b25ab6db))
- **pptx:** Keep a cleared value and its note from one person ([01629a7](https://github.com/ChristopherVR/ooxml/commit/01629a70427a40465f60c45055515ad11b4fff3f))
- **pptx:** Do not undo a cell edit into an equal row ([13ceb43](https://github.com/ChristopherVR/ooxml/commit/13ceb4376054f6628771ce3adaa46908be0fff08))
- **pptx:** Share that a notes page lost its last object ([f5c87a6](https://github.com/ChristopherVR/ooxml/commit/f5c87a6941be32fcd56008f153369d06de50f7df))
- **pptx:** Keep the background of a slide restored in a room ([c5b7925](https://github.com/ChristopherVR/ooxml/commit/c5b7925772a478cf2c1c73f4a6afbae994f5c08b))
- **pptx:** Do not hide what is typed in cells being merged ([8d88833](https://github.com/ChristopherVR/ooxml/commit/8d888331bb44aca39118ff5c1cbecdb6a9d1b7f2))
- **pptx:** Give a series added to a joined chart its own cells ([a4b15aa](https://github.com/ChristopherVR/ooxml/commit/a4b15aa9b883b2b8ba064d088da15993f4324609))
- **pptx:** Read and set exact shape positions in the object model ([607d9c9](https://github.com/ChristopherVR/ooxml/commit/607d9c9b8471f9b14fe62516fe33eb01949acafb))
- **pptx:** Leave out every inherited shape with a foreign macro ([88b48c2](https://github.com/ChristopherVR/ooxml/commit/88b48c22c40036e0ed68e1713978a61bc63c4ab6))
- **pptx:** Save the link of a text that is one run ([75c4654](https://github.com/ChristopherVR/ooxml/commit/75c46544a161d8bbc03ebb218dfe0d5f0dbddea7))
- **pptx:** Keep warning about a layout shape that has a twin ([cd67231](https://github.com/ChristopherVR/ooxml/commit/cd67231bd9ad4a640c0d4b3bbe65786d5c5e3f67))
- **pptx:** Save an inherited chart or diagram that was moved ([a8b43bf](https://github.com/ChristopherVR/ooxml/commit/a8b43bfb1d854e4312ee357eca387174e2e98fd1))
- **pptx:** Embed a loaded picture that becomes a shape's own fill ([8979ef5](https://github.com/ChristopherVR/ooxml/commit/8979ef5658119bd121432d4b54d680c8f5d4174c))
- **pptx:** Keep the look of words when a diagram is laid out again ([5e475a6](https://github.com/ChristopherVR/ooxml/commit/5e475a628a64e21ec685f8f23e4e0303b2a9c4ad))
- **docx:** Leave a comment id out of a copy when it has no comment ([7aa8fc9](https://github.com/ChristopherVR/ooxml/commit/7aa8fc91d27febc1d8e8445cf3f73c9571f29433))
- **docx:** Draw a shared page whatever its paragraphs hold ([d7adabf](https://github.com/ChristopherVR/ooxml/commit/d7adabf4a41aa4ce9d80e14a6bb42d3e8032ddab))
- **text:** Merge two people's changes by whole words ([c891dfb](https://github.com/ChristopherVR/ooxml/commit/c891dfbbaec77de2446c51267c9da448a2e52986))
- **xml:** Ask when a moved paragraph was also edited ([e1c1c2d](https://github.com/ChristopherVR/ooxml/commit/e1c1c2d6e2667ecca0dc6bfadc6b4ea9867c4f6f))
- **pptx:** Save a move within one whole pixel ([4bbf03f](https://github.com/ChristopherVR/ooxml/commit/4bbf03fa6493a7eece768ff4ba00af9eac7fe1de))
- **pptx:** Keep a cell merge when both typed the same text ([edf37a1](https://github.com/ChristopherVR/ooxml/commit/edf37a12ff114328ad8c81b51db4e7af93883e90))
- **pptx:** Keep whole words when a shared text changes twice ([6b40804](https://github.com/ChristopherVR/ooxml/commit/6b40804d835c9356666c87c48af3d614b02acb53))
- **pptx:** Save the format given to every word of a text ([b25dff9](https://github.com/ChristopherVR/ooxml/commit/b25dff9cef8157765d285eb6e91bb924c0c7a46d))
- **pptx:** Keep the notes of older decks once on the notes page ([16783e0](https://github.com/ChristopherVR/ooxml/commit/16783e08ae721fcda9cab0fe8261909db0fe4ca4))
- **xlsx:** Redraw a PivotTable two people changed at once ([87a21a1](https://github.com/ChristopherVR/ooxml/commit/87a21a14e449950ca9361eb75c693df629352460))
- **xlsx:** Bound the work after two people change a PivotTable ([7746415](https://github.com/ChristopherVR/ooxml/commit/7746415d2a7b4913f36d9c85ea234a51be41442c))
- **xlsx:** Send the cells of a PivotTable refreshed after a clash ([97c13b7](https://github.com/ChristopherVR/ooxml/commit/97c13b7064a01e37f5472368ac91fb2c69162f94))
- **xlsx:** Keep a layout change when a colleague formats the report ([5419a58](https://github.com/ChristopherVR/ooxml/commit/5419a588ddba82d048ba0ee9bfcdeada2f33ac7e))
- **docx:** Check bookmark edges when a building block is put in ([400c7d1](https://github.com/ChristopherVR/ooxml/commit/400c7d187fb77c59d7fd969759b6dafd27fe541e))
- **docx:** Keep dragged paragraphs of a shared document whole ([4bcea43](https://github.com/ChristopherVR/ooxml/commit/4bcea43095ae064bde08b680c07f6f9c86e5fbd3))
- **docx:** Keep bookmarks in blocks an edit takes out and puts back ([67de99f](https://github.com/ChristopherVR/ooxml/commit/67de99fa4ff71183f6bbfb0dbea835208e2dd2df))
- **docx:** Leave a copied paragraph's source alone in a shared document ([f55238c](https://github.com/ChristopherVR/ooxml/commit/f55238c7d3d226bccb6b1c564adf0dcd9760c896))
- **docx:** Repair ids that were repeated before an edit ([e9a3708](https://github.com/ChristopherVR/ooxml/commit/e9a37083ad3f33a3b9bace9283fc93668704075f))
- **docx:** Add text containers only to paragraphs this editor wrote ([1a0bcdb](https://github.com/ChristopherVR/ooxml/commit/1a0bcdba4da6e9032c1d26b15030682eabab8104))
- **docx:** Keep a bookmark only with the text it was on ([252277a](https://github.com/ChristopherVR/ooxml/commit/252277adbb19465a237a0d05b066d78c0f19fee3))
- **pptx:** Save a box format past list numbers and separators ([03f4626](https://github.com/ChristopherVR/ooxml/commit/03f46264da073a6fd53c73713037944293b5ee7b))
- **text:** Ask when both rewrote one phrase differently ([878c1f6](https://github.com/ChristopherVR/ooxml/commit/878c1f6d61320e25ecae245c19a1334de4e06599))
- **xlsx:** Keep text typed where a shared PivotTable was ([ee8c4d8](https://github.com/ChristopherVR/ooxml/commit/ee8c4d82c26258d1262b98ae100138bbea83472b))
- **xlsx:** Keep a mixed PivotTable marked when a row moves it ([ba9bbbc](https://github.com/ChristopherVR/ooxml/commit/ba9bbbc0c87a39e267c94e86d00240f27e2650ab))
- **xlsx:** Notice foreign cells in a PivotTable by who wrote them ([75a36be](https://github.com/ChristopherVR/ooxml/commit/75a36be856266244fb3527793ced45a65565856e))
- **pptx:** Keep a shared chart when an edit made in a gap is undone ([48a2540](https://github.com/ChristopherVR/ooxml/commit/48a25409c31bc374b1608a786616fd76471d06b5))
- **pptx:** Keep typed text once when its paragraph is broken ([4137407](https://github.com/ChristopherVR/ooxml/commit/41374075307f28a29d611a2b707b8c12d56180c8))
- **pptx:** Merge an edit made while a table is still arriving ([83b6ac9](https://github.com/ChristopherVR/ooxml/commit/83b6ac99d20ae6f249bf7e0860d4f4eca362c374))
- **text:** Ask when few words are left between two rewrites ([628261d](https://github.com/ChristopherVR/ooxml/commit/628261d7ced8ff2d60973068578da3c282d5902c))
- **pptx:** Read a deck whose table a peer spoiled and took out ([c4932b3](https://github.com/ChristopherVR/ooxml/commit/c4932b3f580691322284728faf139dcbbaafb7f6))
- **pptx:** Keep a table that came after the change replacing it ([eaa2273](https://github.com/ChristopherVR/ooxml/commit/eaa22732b60225f76b977679d25fc21b8679da3e))
- **docx:** Report nothing about a blank document ([a1016bc](https://github.com/ChristopherVR/ooxml/commit/a1016bc72f223aad5c6b3812b8d9a94d8df7513a))
- **pptx:** Draw every SmartArt item after a layout change ([d52ac58](https://github.com/ChristopherVR/ooxml/commit/d52ac58516a3de7491fdfa89d3d823d68b447c7f))
- **pptx:** Offer only SmartArt layouts that show all the text ([16c7f95](https://github.com/ChristopherVR/ooxml/commit/16c7f95061742ffdca5d9936f78eb8da2f9cc87d))
- **docx:** Find the folder of a long part name in one pass ([6857daf](https://github.com/ChristopherVR/ooxml/commit/6857daf3c939703fd10e6086d02eacbe8e001c12))

#### Performance

- **visio:** Load master drops and master edits with the first one ([d3240df](https://github.com/ChristopherVR/ooxml/commit/d3240df309b28fc59bb838c1393283a7193aca76))
- **visio:** Read one ShapeSheet without the rest of the drawing ([4534dde](https://github.com/ChristopherVR/ooxml/commit/4534ddecb485f5c2a9ec33298ae23841dca041ce))
- **visio:** Load what few drawings need as one module ([a179631](https://github.com/ChristopherVR/ooxml/commit/a179631344bfa709221fba639ebe4750a51adac0))
- **pptx:** Measure a wrapped line in proportion to its length ([fe3e7ff](https://github.com/ChristopherVR/ooxml/commit/fe3e7ff962a633804eea22340d433b3087195d37))
- **pptx:** Load the deck-only svg checks with the deck export ([4700457](https://github.com/ChristopherVR/ooxml/commit/4700457ec783549686abb816e6b6a8946ade5c9d))
- **email:** Fit the entry in its byte budget and report failed loads ([b8f41f0](https://github.com/ChristopherVR/ooxml/commit/b8f41f07e0f5bed64ef739641a990f09a32fc449))
- **docx:** Find a run's drawing without loading the writer ([e00d7eb](https://github.com/ChristopherVR/ooxml/commit/e00d7eb307cdb8f9cd1e4ba1e6bc64a68e40e246))
- **docx:** Read the ribbon ids from their labels ([44e9a70](https://github.com/ChristopherVR/ooxml/commit/44e9a70bb89372107f2947c1836de1affa224ac7))
- **pptx:** Load less with the converter and the presentation entry ([2381576](https://github.com/ChristopherVR/ooxml/commit/2381576bc0bdc5024839a1a8a09ab0b0401015a7))
- **xlsx:** Do only the elimination steps MDETERM and MINVERSE need ([1fcc5de](https://github.com/ChristopherVR/ooxml/commit/1fcc5dee9076d7ae5f13faf763b23160b3caa5cd))
- **geometry:** Drop shape definitions that nothing can reach ([8dd51e3](https://github.com/ChristopherVR/ooxml/commit/8dd51e39259b28d18bef8c6ecc6060b73c64dac1))
- **geometry:** Give the preset shapes an entry of their own ([817890a](https://github.com/ChristopherVR/ooxml/commit/817890a05275e45cb94fad0060500ece14c60957))
- **docx:** Keep the workbook model out of mail merge ([bfbeaa7](https://github.com/ChristopherVR/ooxml/commit/bfbeaa7d0a6056b808414e154cb85daa0dc44f86))
- **docx:** Keep the altChunk readers out of the loader's bundles ([22e9393](https://github.com/ChristopherVR/ooxml/commit/22e93930c249c8960e05ba2e9eb7ad0f99495048))
- **xlsx:** Load the connection writers only for edited workbooks ([3fd0687](https://github.com/ChristopherVR/ooxml/commit/3fd06872d11cf0a6a1483576edcf6b9d9ba550aa))
- **pptx:** Hold the Strict and Transitional schema names once ([38a7f6e](https://github.com/ChristopherVR/ooxml/commit/38a7f6e172bda3699fb2599f847d23618c47f6a0))
- **pptx:** Keep the .ppt parser out of the first download ([1d08ae7](https://github.com/ChristopherVR/ooxml/commit/1d08ae75b5bee65e392b99f9199c4220e6dc0e77))
- **pptx:** Take text, drawingml and geometry from their entries ([7f8a5ec](https://github.com/ChristopherVR/ooxml/commit/7f8a5ec70df00d1902baf4aa42289c54bab72cdc))
- **visio:** Load the signature verifier only for a signed drawing ([97dbd3f](https://github.com/ChristopherVR/ooxml/commit/97dbd3f36b59b1716c4976e6aaf14531b97e6c00))
- **xml:** Share the repeated steps of the readers and the merge ([72999f1](https://github.com/ChristopherVR/ooxml/commit/72999f1d9e9c17adaeadf3550ab74d62135737ce))
- **xml:** Describe the namespaces and the light element above them ([48e7eca](https://github.com/ChristopherVR/ooxml/commit/48e7eca736877f5eebca1bbf161a54f3d44d5053))
- **docx:** Leave source paths out of the docx/ui bundle ([cb1a40c](https://github.com/ChristopherVR/ooxml/commit/cb1a40c85fd3174071ea1b23c6c42f1d31ce1b7a))
- **docx:** Keep the accessibility rules out of layout and ui bundles ([9e27f5a](https://github.com/ChristopherVR/ooxml/commit/9e27f5a58ef09f951aa434e90c3060aaa720ab99))
- **docx:** Load the three-way merge on demand ([c598b43](https://github.com/ChristopherVR/ooxml/commit/c598b430671c24449bbdd03c9202c6b855bbc655))
- **docx:** Keep picture and WordArt editing out of the loader ([9d99e2c](https://github.com/ChristopherVR/ooxml/commit/9d99e2c2a4e7c0021be69defb229b36eb1ab7eb0))
- **drawingml:** Move WordArt and picture editing to subpaths ([d677bb9](https://github.com/ChristopherVR/ooxml/commit/d677bb97b70edf614f51ee5e8211ff6bc8fc9ca9))
- **drawingml:** Take WordArt theme fallbacks out of the main entry ([b7ee963](https://github.com/ChristopherVR/ooxml/commit/b7ee963da5f3c4f2a15004256e8ea660f9d468a2))
- **drawingml:** Read WordArt colours with the shared colour reader ([56ae070](https://github.com/ChristopherVR/ooxml/commit/56ae070376387413384015ba99959775540b82ff))
- **docx:** Load text box editing and WordArt handles on demand ([5f63711](https://github.com/ChristopherVR/ooxml/commit/5f63711e0ccb4fef37cece5a5edfff5f6a8af15d))
- **drawingml:** Shorten the WordArt gradient reader and drawing ([69bdcd9](https://github.com/ChristopherVR/ooxml/commit/69bdcd9d8051a79caa05b2b264ca469574ac6963))
- **drawingml:** Keep table comments out of the shipped bundle ([454d8d9](https://github.com/ChristopherVR/ooxml/commit/454d8d99141fd729aabb539ebf81dc47a18cfe8e))
- **pptx:** Wait only for the table cells that hold a picture ([445c9a2](https://github.com/ChristopherVR/ooxml/commit/445c9a2fb57aef59e8d9ec3238f14d43d6e05882))
- **text:** Keep the font tables' notes out of the bundles ([8fc4c01](https://github.com/ChristopherVR/ooxml/commit/8fc4c01a1a61aff1fdeb1e399e480e43e9d21d9d))
- **text:** Join neighbouring script ranges ([d425b45](https://github.com/ChristopherVR/ooxml/commit/d425b4516a242d6b726446c8a7733e8bafbe60b9))
- **text:** Shorten the merge of whole words ([1fbf1ca](https://github.com/ChristopherVR/ooxml/commit/1fbf1ca1814b00620292f752af81ac5f2f8cb7dc))
- **xml:** Decode replaced characters with one decoder ([ee5f655](https://github.com/ChristopherVR/ooxml/commit/ee5f6556a21d8f58c3892e28d749b1dffa666e88))
- **visio:** Load picture compression when it is used ([98a84e6](https://github.com/ChristopherVR/ooxml/commit/98a84e662bc887c7a3a2030c3863435e11235066))
- **xml:** Merge lists of unnamed items in a module of its own ([f8b6695](https://github.com/ChristopherVR/ooxml/commit/f8b6695beb7ba7c053e83ff2de75ec127fd652f1))
- **text:** Keep the text and XML entries in their byte budgets ([1de0118](https://github.com/ChristopherVR/ooxml/commit/1de0118217e738e6f479046d6626f2f522164dce))

#### Refactor

- **geometry:** Share one longest increasing run helper ([8853a03](https://github.com/ChristopherVR/ooxml/commit/8853a03a2c60cba0e774b405da8298c71408406d))
- **pptx:** Move the notes segment functions to the core ([9c52cee](https://github.com/ChristopherVR/ooxml/commit/9c52ceea7f91dc0f025b7f0d8a9a5360ec45cca2))
- **pptx:** Drop an unused import from the element writer ([479d29e](https://github.com/ChristopherVR/ooxml/commit/479d29e11d8368b58c4f5b74e0dca30ab078fb8e))
- **pptx:** Drop unused names from the slide animation list ([6b9b521](https://github.com/ChristopherVR/ooxml/commit/6b9b52173b4e950f533b94f186e51f5000f41049))
- **opc:** Share custom xml parts between word and powerpoint ([ee9a468](https://github.com/ChristopherVR/ooxml/commit/ee9a468aa1e2333a73fd48c46c4800c44d738fcf))
- **opc:** Escape store ids and keep the tool schemas small ([b2bf109](https://github.com/ChristopherVR/ooxml/commit/b2bf109af364bda24f34cf536a3045787ee13bd7))
- **pptx:** Share the table line keys and the tag part rules ([f291750](https://github.com/ChristopherVR/ooxml/commit/f291750353800daf9aa02d94526c8b084e3997fc))
- **pptx:** Keep one table of cell border keys ([a87d917](https://github.com/ChristopherVR/ooxml/commit/a87d9177321e9fdd458db722d351a4cc205d0856))
- **pptx:** Move the master undo record to the core ([418e9b3](https://github.com/ChristopherVR/ooxml/commit/418e9b332fc3237987c26b2c07a1133c9e8b2edb))
- **drawingml:** Share picture looks and background removal ([5f4d672](https://github.com/ChristopherVR/ooxml/commit/5f4d6728ae3b8a51795a2370ede156c249c374ab))
- **pptx:** Shorten the notes caret and the edit notes ([13d4328](https://github.com/ChristopherVR/ooxml/commit/13d4328c0a4a5c567a79705bdf936df2d1c761e2))
- **pptx:** Say which customer data names are kept as two tests ([fb99304](https://github.com/ChristopherVR/ooxml/commit/fb9930462a388d0eeef6d160af90001ded73cb78))

#### Documentation

- **pptx:** State what the colour views do with an object's bwMode ([4880cb5](https://github.com/ChristopherVR/ooxml/commit/4880cb55de452db74b224afec65513d83c7aa6b1))
- **pptx:** Describe and test the PDF export of a file ([403713e](https://github.com/ChristopherVR/ooxml/commit/403713ed3332c62d228cbcf825ae5d1c03a2a5e2))
- **docx:** Say when the page and slide callbacks are called ([8fe4f62](https://github.com/ChristopherVR/ooxml/commit/8fe4f62b3f071c7223d1ed4be9d9257500d8262f))
- **xlsx:** List the edit links work that already landed ([79a9fb0](https://github.com/ChristopherVR/ooxml/commit/79a9fb016003ed0a1ee92b414a2df06765116481))
- **xlsx:** Say what the excel-2 evidence does not cover ([d6be7cc](https://github.com/ChristopherVR/ooxml/commit/d6be7ccb694ed89ebd5f401b8a87dd0d502a2362))
- **docx:** Describe nested regions and pictures in mail merge ([9bdbfbb](https://github.com/ChristopherVR/ooxml/commit/9bdbfbbbf611e1b0f667107db63079296f190c76))
- **pptx:** Describe the object model and the new tools ([a2dae81](https://github.com/ChristopherVR/ooxml/commit/a2dae8117845332e7a98c4d8a5c52e15fb74dc05))
- **core:** List the picture and WordArt editing subpaths ([0af9481](https://github.com/ChristopherVR/ooxml/commit/0af94819f8b87f24c07570b10d64e422316fe1b5))
- **pptx:** Say what the id of an added slide was before 3.0 ([aafb308](https://github.com/ChristopherVR/ooxml/commit/aafb308b597cebb074bff2769696260b1cbde31c))
- Keep only open items on the parity checklist ([ff77f98](https://github.com/ChristopherVR/ooxml/commit/ff77f98c66a78b8a3b0ed718eb23a0e6d31bebf5))

#### Testing

- **visio:** Edit connected shapes and dropped masters at random ([d69ac88](https://github.com/ChristopherVR/ooxml/commit/d69ac88c949cb42b224f12327cf6add879ac05d9))
- **collab:** Guard word and excel against reverting a collaborator ([1b0a202](https://github.com/ChristopherVR/ooxml/commit/1b0a2020b7c02bb2b2430a8278aaac95d7205e70))
- **pptx:** Name the linked picture the svg export must drop ([de319a4](https://github.com/ChristopherVR/ooxml/commit/de319a45d8fb941972756c85e5c040b4f5171094))
- **docx:** Type the nested preview case as a read-only list ([c0acfd3](https://github.com/ChristopherVR/ooxml/commit/c0acfd3ae1f1751d1c95d5f4e22a6eda25d37ed0))
- **pptx:** Look for the bullet picture by name in the svg corpus ([918e984](https://github.com/ChristopherVR/ooxml/commit/918e984348184c669c0452a19580fcff6d94da1e))
- **pptx:** Cover a deleted slide that comes back after a save ([7f4c85c](https://github.com/ChristopherVR/ooxml/commit/7f4c85cea615d0531606fda24d6069e25eccc3c0))
- **pptx:** Undo a layout background within the strict types ([0d92067](https://github.com/ChristopherVR/ooxml/commit/0d9206780aa268514000a80a19356320001a7181))
- **docx:** Use tables whose columns cannot be paired ([8eac37a](https://github.com/ChristopherVR/ooxml/commit/8eac37ae4321b0ffb99b60c45c0427040144825d))
- Stand on their own stubs and part names ([f8aae57](https://github.com/ChristopherVR/ooxml/commit/f8aae57a6f64004cf76a89c24867a2e857bb0b4e))
- **pptx:** Give the slide loader stubs real markup ([918d584](https://github.com/ChristopherVR/ooxml/commit/918d584d4c10bad15d70099c3bacd5a93a844be3))
- **pptx:** Give the layout harness its slide parts ([70ff2e6](https://github.com/ChristopherVR/ooxml/commit/70ff2e65210aebe5d065a7e96eb0a0c33a9bc537))
- **pptx:** Expect the refusal a loading deck gives ([fb6f6d6](https://github.com/ChristopherVR/ooxml/commit/fb6f6d6ef86a8a8b2d0f488f3a1f31a7ab1a7f53))
- **pptx:** Find saved slides by part, not by id ([ecbfd8f](https://github.com/ChristopherVR/ooxml/commit/ecbfd8f208f1962ea694bf0eba387a0f27b1e34d))
- **docx:** Correct inputs that the program rightly treats otherwise ([0b7110c](https://github.com/ChristopherVR/ooxml/commit/0b7110c7bb5b1949d66c38d19b06bcfa568d2497))
- **docx:** Record the new names of the public surface ([4bd4ae3](https://github.com/ChristopherVR/ooxml/commit/4bd4ae3fd3d45ccf60e2970b9ee0b91095483a73))
- **visio:** Correct expectations written before a first run ([db3240a](https://github.com/ChristopherVR/ooxml/commit/db3240a58b6e5de80d5caacc317df012d64cf1cc))
- **xlsx:** Correct expectations written before a first run ([0166e51](https://github.com/ChristopherVR/ooxml/commit/0166e51a55cb9e1899cb49a41ab6b5ec751e7833))
- Correct vba, pdf and equation expectations ([e397565](https://github.com/ChristopherVR/ooxml/commit/e3975659a307d5d65559e85af6cb0382d9d9f627))
- **pptx:** Find a new slide's part in the saved deck ([a1d1590](https://github.com/ChristopherVR/ooxml/commit/a1d1590a63257ae4d8f83fa14537529dac0ae8b3))
- **pptx:** Expect the shared table where a merge has no place ([fd19f10](https://github.com/ChristopherVR/ooxml/commit/fd19f10230374d03788c7665f18d73e850843233))
- **pptx:** Find cell colours written with an end tag ([c673551](https://github.com/ChristopherVR/ooxml/commit/c6735513eb933ab5bd3fa3fe3d02157827e5b77c))
- **pptx:** Correct save tests that never ran ([a3905a1](https://github.com/ChristopherVR/ooxml/commit/a3905a147e0778edfd3a5b83b7526ba4e970cf88))
- **pptx:** Record the chart parts both writers now agree on ([9abe855](https://github.com/ChristopherVR/ooxml/commit/9abe85561be8bd14cda79ed6269f9f831242872c))
- **xlsx:** Cover refresh, formatting and late merges of PivotTables ([ad1607b](https://github.com/ChristopherVR/ooxml/commit/ad1607b892c70d94f382ecb297fd743054cbb1e9))
- **xlsx:** Record the new names of the public surface ([8a6e78f](https://github.com/ChristopherVR/ooxml/commit/8a6e78f1d0d596cee4d8239bf7b375850bd5e5c0))
- **xlsx:** Cover foreign and retyped cells in shared PivotTables ([409ec3b](https://github.com/ChristopherVR/ooxml/commit/409ec3bfc96cbb78b8ead707c84ff874e1bb008d))
- **xlsx:** Set the limits of the PivotTable location case ([8a47bb2](https://github.com/ChristopherVR/ooxml/commit/8a47bb2ecdf92e0db31aa8d0ad15c021e3c397e9))
- **docx:** Expect no standing note about styles ([2a21f2f](https://github.com/ChristopherVR/ooxml/commit/2a21f2fc289abbb95c70f2deb725977d7cb4b1e4))
- **core:** Give two hostile email cases time on slow runners ([f0b7cab](https://github.com/ChristopherVR/ooxml/commit/f0b7cabed6305e23f5b0862583fae7c6cb195505))
- **opc:** Cover zip directories that overstate their entries ([50dfc82](https://github.com/ChristopherVR/ooxml/commit/50dfc82e5687d099da82465acc85649fad3ca7d0))

#### Build & CI

- **pptx:** Build the effect and silhouette modules as entries ([c0bfa71](https://github.com/ChristopherVR/ooxml/commit/c0bfa71de22815676d634ea6201b834d2e6dccbe))
- **pptx:** Bundle the effect and silhouette modules as entries ([76a0be2](https://github.com/ChristopherVR/ooxml/commit/76a0be20670b81a8dc0962938b2bcf834d2993c5))

#### Styling

- **text:** Format the styled run wrapper ([c62fee9](https://github.com/ChristopherVR/ooxml/commit/c62fee9e3b344a83c52f71f1feb9b7f3bd3cd248))

#### Chores

- Merge main into the parity work ([109abe2](https://github.com/ChristopherVR/ooxml/commit/109abe29a3f445c98c101d6e0a85dcde9cf63b87))
- Merge main into the 3.0 work ([caa37ee](https://github.com/ChristopherVR/ooxml/commit/caa37ee25ca04bc3b487fe0a9919f3b686fbaa95))

## [2.24.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.24.1) - 2026-12-22

### Bug Fixes

- **text:** Merge two people's changes by whole words ([f05371f](https://github.com/ChristopherVR/ooxml/commit/f05371ff1f08eb452963db53675eabab80777ba5))
- **text:** Ask when both rewrote one phrase differently ([a37a2ad](https://github.com/ChristopherVR/ooxml/commit/a37a2ad1f48286154db4ec43b8e5c894ed614a14))

## [2.24.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.24.0) - 2026-12-22

### Features

- **docx:** Add Phonetic Guide to Word's Home tab ([f72febd](https://github.com/ChristopherVR/ooxml/commit/f72febd82133e8d9aeaa31df34bdecd637a33b01))
- **docx:** Add Text Effects and Typography to Word's Home tab ([1602ace](https://github.com/ChristopherVR/ooxml/commit/1602ace299624fe557b0e97cd338d560b6d9b8f7))
- **xlsx:** Show queries and connections in a task pane ([22777ff](https://github.com/ChristopherVR/ooxml/commit/22777ff5cfb7235e91722031dd42a12b7b9ee6ea))
- **xlsx:** Draw shape effects and reflections in PDF export ([998f8eb](https://github.com/ChristopherVR/ooxml/commit/998f8ebb47f689830b8c66effa599e2327066bcb))
- **xlsx:** Draw 3-D rotation, extrusion and bevels on shapes ([8ff7182](https://github.com/ChristopherVR/ooxml/commit/8ff71825f319ed9db22c496611b264639aebc952))
- **xlsx:** Switch sheet views while sharing, filter them by colour ([2a124e9](https://github.com/ChristopherVR/ooxml/commit/2a124e95fd92103dbabf91aa1c5ed604b0e74e99))
- **docx:** Add and delete repeating section items headlessly ([0a1fcf1](https://github.com/ChristopherVR/ooxml/commit/0a1fcf12ceade63b12156cb393283658f41dd986))
- **docx:** Edit repeating sections and insert picture controls ([5bebeae](https://github.com/ChristopherVR/ooxml/commit/5bebeae9dd32327b1eeda7ce521c216db05d985f))
- **docx:** Keep, insert and fill nested inline content controls ([a559d5d](https://github.com/ChristopherVR/ooxml/commit/a559d5d5860c88a43e80f8172d9875f455f08116))
- **docx:** Insert and use building block gallery controls ([81b2fdf](https://github.com/ChristopherVR/ooxml/commit/81b2fdf60c0b8828b1bea154ac02ae15a331cdab))
- **vba:** Run forms with choices, lists, spin buttons and scroll bars ([a38ef3e](https://github.com/ChristopherVR/ooxml/commit/a38ef3e04ca8a734ec67e3deb4aeba3aff01a923))

### Bug Fixes

- **docx:** Keep both notes when two people add one at once ([768b754](https://github.com/ChristopherVR/ooxml/commit/768b754cab487d9ba37918ec1e58c5b1ad05f39f))
- **docx:** Draw shared note ids from the range Word accepts ([23d7bcf](https://github.com/ChristopherVR/ooxml/commit/23d7bcf1fadf1caf63f7893b6382efc68144521c))
- **docx:** Settle shared notes at once, whatever a room holds ([92b8bea](https://github.com/ChristopherVR/ooxml/commit/92b8bea057c2da64e787efbdcd4f26a445699d97))
- **docx:** Bring a note back with its reference in a shared document ([f789f47](https://github.com/ChristopherVR/ooxml/commit/f789f47c405f5bfa97a59d59e51291d83a2c4c60))
- **docx:** Make text effects and phonetic guides match Word ([563a0ef](https://github.com/ChristopherVR/ooxml/commit/563a0efc4bf820bfca2bc5f3ddca485b66bab260))
- **docx:** Offer right vertical phonetic guides and harden the new effects ([326e290](https://github.com/ChristopherVR/ooxml/commit/326e2908bf5674f2ded48df77df35be8224b722a))
- **docx:** Keep bookmarks on their text through undo and shared edits ([bcbcd95](https://github.com/ChristopherVR/ooxml/commit/bcbcd95e22938fc4d22b18213cc4c7dc2cda32af))
- **docx:** Undo only this person's notes in a step session ([7213902](https://github.com/ChristopherVR/ooxml/commit/7213902ce4a07fd8c3422526e1cb09fbf388b1bc))
- **docx:** Keep bookmarks and undo steps apart in the format dialogs ([40a20db](https://github.com/ChristopherVR/ooxml/commit/40a20dbe6dece77baa491b6da815526c925f7aa1))
- **docx:** Check the text effects of a shared document ([d4b79ad](https://github.com/ChristopherVR/ooxml/commit/d4b79adcff1f561bb6d46dc609a7896ed15379ae))
- **xlsx:** Keep a sorted view's order when nothing changed ([ce0d29a](https://github.com/ChristopherVR/ooxml/commit/ce0d29a5df06f47209854ef3ee8afe3a922e9adf))
- **xlsx:** Keep the results of a sheet view out of the room ([505b0cd](https://github.com/ChristopherVR/ooxml/commit/505b0cd4ffc6e4bc8c6f3e8db7520c059cb10d66))
- **xlsx:** Bound repeated and missing headers of imported tables ([79b06c1](https://github.com/ChristopherVR/ooxml/commit/79b06c13a85597553c4627e46e4e22eb1b77c1b2))
- **xlsx:** Share each sheet view on its own and keep it saveable ([e831a89](https://github.com/ChristopherVR/ooxml/commit/e831a8931275d2533d8d80e15109958410e3d0fa))
- **xlsx:** Mark results read from a room as possibly stale ([df02858](https://github.com/ChristopherVR/ooxml/commit/df0285867d382cdea008c842b31e2f62a81bb063))
- **xlsx:** Settle the format of shared sheet views ([30044da](https://github.com/ChristopherVR/ooxml/commit/30044da1c819194e609f364d9b978c31d31fbdc3))
- **docx:** Keep repeating section edits on their item and data ([87afaa4](https://github.com/ChristopherVR/ooxml/commit/87afaa46e936401e04f79ed1ddf24de3e86b0ad6))
- **docx:** Keep ranges and shared edits around replaced controls ([0de12d7](https://github.com/ChristopherVR/ooxml/commit/0de12d7e4f746eb54dcabab9f943fc94fe152910))
- **docx:** Write every control around a new table's rows and cells ([b47ae98](https://github.com/ChristopherVR/ooxml/commit/b47ae983ceb850204e8404cef7db82702a1630c1))
- **docx:** Move reordered repeating items with their data on save ([9b43e6f](https://github.com/ChristopherVR/ooxml/commit/9b43e6f802689aff5bd6895004d0baecc3e4c411))
- **docx:** Read the content controls around pictures as those of text ([1d944f7](https://github.com/ChristopherVR/ooxml/commit/1d944f749815616b7440af4aeec159232d200752))
- **docx:** Leave notes and comments out of inserted building blocks ([b4809a9](https://github.com/ChristopherVR/ooxml/commit/b4809a90933ec67865af744d5ff2d65ff57ed86b))
- **docx:** Refuse item edits in a cell that also holds a table ([a3184c8](https://github.com/ChristopherVR/ooxml/commit/a3184c8b86d884474dd7873747cb76ebbeb3cc77))
- **docx:** Read tables inside the content controls of a cell ([0c9b046](https://github.com/ChristopherVR/ooxml/commit/0c9b046f3281d9d9620fd173120c9dd28cdf5e85))
- **docx:** Keep a table put in a cell of an existing table ([1f14a56](https://github.com/ChristopherVR/ooxml/commit/1f14a566ca05a5afe4c53b27bd452c71b8b44c2b))
- **docx:** Say what an inserted building block leaves out ([8603101](https://github.com/ChristopherVR/ooxml/commit/860310160ef58ed5a6052c5ceb40ca5791bc1458))
- **docx:** Keep an editable range on the paragraphs that move ([09d90db](https://github.com/ChristopherVR/ooxml/commit/09d90db38fc5714abbbdbdc17c2456fe2bd840cd))
- **vba:** Reset forms after a trapped Initialize failure ([6a1f1ac](https://github.com/ChristopherVR/ooxml/commit/6a1f1ac22fab5db885b4f5068ea8fade53e4d0e8))
- **vba:** Read form headers in one pass and honour project constants ([77cfd14](https://github.com/ChristopherVR/ooxml/commit/77cfd1405502f5d40c339b5bf520a02ed5e1040e))
- **docx:** Draw nested table previews from co-authors as text only ([307e6f7](https://github.com/ChristopherVR/ooxml/commit/307e6f73beb627c93543cd86be28f9d668addfbc))
- **docx:** Keep fields that reach outside a document out of pastes ([7df497f](https://github.com/ChristopherVR/ooxml/commit/7df497f20473ec6040df34f25760d0d3c55efad9))
- **docx:** Draw shared field, picture and border values as text ([32a4d1f](https://github.com/ChristopherVR/ooxml/commit/32a4d1f783f5ba8c726d056de7a3b7128dd44235))
- **docx:** Keep a new section's header when the next one changes ([7ba3425](https://github.com/ChristopherVR/ooxml/commit/7ba342503d95e80a6c0a6991e50cefbde918f590))
- **pptx:** Never write a custom show entry without its slide ([04774c9](https://github.com/ChristopherVR/ooxml/commit/04774c9912925e11fb65321fb520103c5640af15))
- **docx:** Save comment markup only as the own document had it ([fc3a466](https://github.com/ChristopherVR/ooxml/commit/fc3a46678e81b08843d0cea355f1dd7e06dca461))
- **docx:** Save drawing markup only as the own document had it ([d2d9e66](https://github.com/ChristopherVR/ooxml/commit/d2d9e669d702e5d186c9e9f4eaeaf8f1a6012d00))
- **docx:** Check the equations of a shared document before saving ([c92a967](https://github.com/ChristopherVR/ooxml/commit/c92a967c2b61f8189ed31318c8c4c3f340486804))
- **docx:** Keep the text of a shared equation that cannot be parsed ([7c8eeaa](https://github.com/ChristopherVR/ooxml/commit/7c8eeaabcd418e57640af24e4123c0543137c0f4))
- **docx:** Check every kept markup of a shared document before saving ([48a1a8e](https://github.com/ChristopherVR/ooxml/commit/48a1a8edb8916d3b97c124ae50c5464c782fdfba))
- **docx:** Keep the paragraphs of WordArt edited in the dialog ([cfe1caa](https://github.com/ChristopherVR/ooxml/commit/cfe1caa61cd2152d3a6516a84a2dc646c17851ed))
- **docx:** Save a shared document without a drawing that fails ([e23c80d](https://github.com/ChristopherVR/ooxml/commit/e23c80d95f3ab216953451548baed54705f6f416))
- **ui:** Keep file > new from saving over the old file ([94bfed0](https://github.com/ChristopherVR/ooxml/commit/94bfed04f02938a24290e6606ed99ca8882f8cc5))
- **pptx:** Keep each kind of content in parts of its own ([2fc2958](https://github.com/ChristopherVR/ooxml/commit/2fc29585612a5e7757d388f59a94005bed87536e))
- **pptx:** Take a saved new presentation as its own file ([2dd34f4](https://github.com/ChristopherVR/ooxml/commit/2dd34f4f22e933a61f6e8d894c8d2372dd49230d))

### Performance

- **docx:** Load the chart painter only for a document with a chart ([00665fd](https://github.com/ChristopherVR/ooxml/commit/00665fd8fd0c1f621dbb15e71829e073bc498804))
- **docx:** Keep the text effect checks inside the Word budgets ([a9e7916](https://github.com/ChristopherVR/ooxml/commit/a9e79160c03c3c533b4bdd13339146963c06458f))
- **xlsx:** Keep the formula engine out of the file loader ([3a534e4](https://github.com/ChristopherVR/ooxml/commit/3a534e42ae1997719713c7d111b0f50902d8777d))
- **drawingml:** Keep the 3-D depth table out of the main entry ([2642848](https://github.com/ChristopherVR/ooxml/commit/2642848e9a68cec51cd7534d84ff241619fdd304))
- **geometry:** Keep the inverse map out of the document entries ([58018ce](https://github.com/ChristopherVR/ooxml/commit/58018ce472d28249e51f8afd557b41447548e40c))
- **geometry:** Leave the inverse map out of the geometry entry ([afca260](https://github.com/ChristopherVR/ooxml/commit/afca260ec184898fd6c6704f8a2be3be0d673c55))
- **xlsx:** Keep the filter evaluator out of the collaboration entry ([178246b](https://github.com/ChristopherVR/ooxml/commit/178246b88b2c02499f528b82905d7608a4b26413))
- **docx:** Load bound repeating sections only when a file has one ([fa4fb3b](https://github.com/ChristopherVR/ooxml/commit/fa4fb3b9bd5923d0655848cbb98dad5fc560367f))
- **docx:** Keep the section data writer in a file of its own ([9462502](https://github.com/ChristopherVR/ooxml/commit/9462502c1455847245bfd29d69e6382f089e4edc))
- **docx:** Minify the syntax of the content controls entry ([80f8805](https://github.com/ChristopherVR/ooxml/commit/80f8805e64ddf5096637b21d25fbc36db1f2489f))
- **vba:** Load the VBA parser and the form element on demand ([2323d63](https://github.com/ChristopherVR/ooxml/commit/2323d6362469c244f3fde3d5bed24ac20260989f))

### Refactor

- **docx:** Type the item check by the controls it reads ([96fd484](https://github.com/ChristopherVR/ooxml/commit/96fd484c70d583a4a1d25bd98beed728a0597fcc))

### Testing

- **docx:** Read an enclosed character from its EQ field ([ab38915](https://github.com/ChristopherVR/ooxml/commit/ab3891547565b6bda5030df550695bead8e77201))
- **xlsx:** Pin pivot date filters and emptied table bodies ([7f1e54e](https://github.com/ChristopherVR/ooxml/commit/7f1e54e55ff597eb32c2c23897f2411cad289bcd))
- **xlsx:** Record the host table import in the load surface ([2b7a698](https://github.com/ChristopherVR/ooxml/commit/2b7a698fbc9bd534b9a72d5037d6d6f56c527882))
- **xlsx:** Cover shared sheet views in the browser ([325b849](https://github.com/ChristopherVR/ooxml/commit/325b8491a4647303bf17e8526d686b1d21b00827))
- **pdf:** Compare JPEG page times instead of a fixed limit ([9806ec7](https://github.com/ChristopherVR/ooxml/commit/9806ec7c1c29d07e143c7ead8f7f5c341d3f9f21))
- **docx:** Type the nested preview case as a read-only list ([5127b14](https://github.com/ChristopherVR/ooxml/commit/5127b14cfa538fd7f40878a7084976d9160a1804))
- Stand on their own stubs and part names ([0b90b75](https://github.com/ChristopherVR/ooxml/commit/0b90b75f3d50fb8782d238e72467cdb834856007))

## [2.23.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.23.1) - 2026-12-21

### Bug Fixes

- **xlsx:** Bound the cells a pass's exact searches keep ([f46984e](https://github.com/ChristopherVR/ooxml/commit/f46984ee7816786d3b2038ecdc48cb53d076c015))
- **xlsx:** Answer overlay lookups as the sheet list scans do ([49097f8](https://github.com/ChristopherVR/ooxml/commit/49097f82bfd3661a56e53087b9267267ab79e89b))
- **xlsx:** Restore a workbook undo scope into the live worksheets ([47a7f38](https://github.com/ChristopherVR/ooxml/commit/47a7f385134753769e7cf1efd1a482fd21656c38))
- **xlsx:** A table header of only spaces keeps its text through a save ([9056a8a](https://github.com/ChristopherVR/ooxml/commit/9056a8a435cd447083c7f444dcf131b62b7d788c))
- **xlsx:** Name a totals-row column of only spaces in double brackets ([fb15226](https://github.com/ChristopherVR/ooxml/commit/fb1522633e1a16d684bd62f1c4220fdfae61e17e))
- **geometry:** Close the filled path of the single brackets and braces ([668eeb4](https://github.com/ChristopherVR/ooxml/commit/668eeb45a0437acee51925bd5cd589ae273dc1f8))
- **docx:** Keep the whole previous page in a tracked page setup change ([4c312a0](https://github.com/ChristopherVR/ooxml/commit/4c312a0dfd8a2a6901c3da8bdaf87961045affbc))
- **xlsx:** Keep the prefix declarations of a kept pageSetUpPr ([26a2ce9](https://github.com/ChristopherVR/ooxml/commit/26a2ce97ee78f15fbb6613e8ac3aa2d49c6a9014))
- **xlsx:** Keep a rich error's vm only while it names that error ([8612581](https://github.com/ChristopherVR/ooxml/commit/8612581a112ee10d5502c75aaeb65177305ecf36))
- **xlsx:** Cap exact search indexes during nested reads ([0484cfa](https://github.com/ChristopherVR/ooxml/commit/0484cfa37ced5594555dad975c8b1384137bad48))
- **xlsx:** Share in-place worksheet restoration across undo scopes ([d956592](https://github.com/ChristopherVR/ooxml/commit/d95659210398f78ac84906310ce3e14aa9156755))
- **xlsx:** Guard rich metadata links before appending values ([53e247a](https://github.com/ChristopherVR/ooxml/commit/53e247adeba60002f9a22babef7ec6baf53b47a0))
- **xlsx:** Count only spreadsheet metadata blocks on save ([99accbe](https://github.com/ChristopherVR/ooxml/commit/99accbe361ff607e1b2fa03cf9b9fbb2e0bbbf8d))

### Testing

- **docx:** Guard layout passes against measuring text again ([f05e3bb](https://github.com/ChristopherVR/ooxml/commit/f05e3bbecee23fa6bc5a0583c310a976b72089fa))
- **docx:** Guard header float anchoring on the per-page story layout ([f2f8b97](https://github.com/ChristopherVR/ooxml/commit/f2f8b97091f6261d82476a3e86cf1b3e7c35c07a))
- **docx:** Guard Word drawing groups through the group shape ([d156fc4](https://github.com/ChristopherVR/ooxml/commit/d156fc48fa7b97c82663639511564e0804219622))

### Dependencies

- **deps:** Bump lib0 from 0.2.120 to 0.2.121 in the yjs group ([aeb1f77](https://github.com/ChristopherVR/ooxml/commit/aeb1f774e70099ce7b64de21a4c2f0b654a8313f))
- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 10 updates ([87e7ee2](https://github.com/ChristopherVR/ooxml/commit/87e7ee217f58ada3a68bafe8341b79c73275902d))
- **deps-dev:** Bump fast-check from 4.11.0 to 5.0.1 ([cd02437](https://github.com/ChristopherVR/ooxml/commit/cd024378586684ba54f5a358b9d83e25ba746a5c))

## [2.23.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.23.0) - 2026-12-20

### Features

- **docx:** Share host clock formats across layout and field updates ([621616e](https://github.com/ChristopherVR/ooxml/commit/621616e60b82e5199c3978819b401b1d5856a3eb))

### Bug Fixes

- **pptx:** Limit room media reads to local object URLs ([7b31131](https://github.com/ChristopherVR/ooxml/commit/7b3113144dd68dfff41312fc97fadaf691e76d54))
- **docx:** Resolve relative page references in headers and footers ([06ec730](https://github.com/ChristopherVR/ooxml/commit/06ec730ea612daa31573aed3c4891b0032ec0776))
- **docx:** Match east Asian time field defaults in Word ([db0a8ae](https://github.com/ChristopherVR/ooxml/commit/db0a8aead088ee7be754328cd76d9160a13ef7a8))
- **docx:** Keep a reference with the opening lines of a footnote ([67c2f18](https://github.com/ChristopherVR/ooxml/commit/67c2f188c6306192016cd52efe1545c3795aa54c))
- **docx:** Round compound border widths through whole twips ([e298654](https://github.com/ChristopherVR/ooxml/commit/e298654e0da970606d8b9f2cb85f9b908377faf7))
- **docx:** Resolve page references across header and footer stories ([d0286ae](https://github.com/ChristopherVR/ooxml/commit/d0286aed0f4e0dd51ad9c954682c07c170f7d9b6))
- **docx:** Lay out vertical phonetic guides beside base text ([9e03628](https://github.com/ChristopherVR/ooxml/commit/9e03628ffb67d2b6976fe2cfc3e2a139edc62ddc))

### Performance

- **docx:** Keep document field updates out of merge previews ([b650a47](https://github.com/ChristopherVR/ooxml/commit/b650a475a9699528595a4095c788df892f71ad6e))

## [2.22.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.22.0) - 2026-12-19

### Features

- **visio:** Evaluate ShapeSheet LANGUAGE for known proofing locales ([4adab32](https://github.com/ChristopherVR/ooxml/commit/4adab323b0a83700b11a50fa4f3279c66b076bb0))
- **visio:** Add dirty and mode events, theme props and action states ([5620206](https://github.com/ChristopherVR/ooxml/commit/5620206f0c9d530952595a82221ee260c60d3dfb))
- **ui:** Let hosts gate live assistant edits and draft in Teams ([fb4d416](https://github.com/ChristopherVR/ooxml/commit/fb4d4167bb2a455f9c374b6dfdf6977ff6052007))
- **automation:** Apply an approved edit as a change to the open file ([15477ee](https://github.com/ChristopherVR/ooxml/commit/15477ee644bd6e90b0c1995c650c335aabc3f105))
- **email:** Print the body alone with header: false ([2f05fcb](https://github.com/ChristopherVR/ooxml/commit/2f05fcb8f30ce3e52ebf9dbe86f158e5bf8d9cc7))
- **pptx:** Load shared pictures from the backing package ([58c7e27](https://github.com/ChristopherVR/ooxml/commit/58c7e27a1f118e400bc79a621347fcd53278e7af))
- **email:** Print right-to-left text, svg drawings and noscript content ([026edae](https://github.com/ChristopherVR/ooxml/commit/026edaea8a2e4f58bd0d69c2e23ecbe46175f16c))
- **docx:** Add three square label sheet layouts to Mailings ([f0edcdb](https://github.com/ChristopherVR/ooxml/commit/f0edcdbae1ad8207c1b01db482e13c472a0c08d3))
- **xlsx:** Save Show/Hide Note and Show All Notes in the workbook ([25b8bed](https://github.com/ChristopherVR/ooxml/commit/25b8bedb2a2729f5a3174a2581aee862b1d757ee))
- **visio:** Reflow list items to the list cells after a drag ([4d8b3a4](https://github.com/ChristopherVR/ooxml/commit/4d8b3a40b7d51aba5307e61b4dade39bfda59857))
- **email:** Draw svg use of elements in the same drawing ([dca8f40](https://github.com/ChristopherVR/ooxml/commit/dca8f40255b817c3e0df5173315d94318636d3c4))
- **email:** Write rtf message body tables as html tables ([f60a642](https://github.com/ChristopherVR/ooxml/commit/f60a642afc63c8d31d7e7a97075367a3bee6a164))
- **email:** Print recurrence, organizer and attendees of invitations ([4429ee4](https://github.com/ChristopherVR/ooxml/commit/4429ee48569d1adecf668633d36082bb49971ee3))
- **xlsx:** Fit linear and growth trends in Fill Series ([8b26bd6](https://github.com/ChristopherVR/ooxml/commit/8b26bd644ae63e142e0b9351b61d6183542613bc))
- **docx:** Show missing bookmarks and cell formats in formulas ([a6d9c3f](https://github.com/ChristopherVR/ooxml/commit/a6d9c3fa9a37dd5028018feee37d160d4fe88e16))
- **docx:** Show Main Document Only for auto numbers outside the body ([a366639](https://github.com/ChristopherVR/ooxml/commit/a366639305786ad1b0a3afbb9c8f376e7e9d783f))
- **docx:** Expand collapsed headings, clear hidden text everywhere ([cfcbee7](https://github.com/ChristopherVR/ooxml/commit/cfcbee73d48d31a7ec476cd752eb4dac8856901d))
- **ui:** Watch VBA expressions while a macro is paused ([0acf10d](https://github.com/ChristopherVR/ooxml/commit/0acf10db8d870daac2a61c3d7eb50a941b51d3f9))
- **ui:** Add conditions to VBA breakpoints ([1aa3fc6](https://github.com/ChristopherVR/ooxml/commit/1aa3fc6b70a4d449312da07e7ba221340f4a7cca))
- **ui:** Print paused VBA values in the Immediate window ([37a0e07](https://github.com/ChristopherVR/ooxml/commit/37a0e07fe284e3acbb74474d10567ba29fff53b8))
- **pptx:** Change Start inside a triggered animation sequence ([4215855](https://github.com/ChristopherVR/ooxml/commit/4215855d07e33ae0a168b2872307d1ad217e1c7c))
- **docx:** Enforce formatting protection in the edit guard ([229eafc](https://github.com/ChristopherVR/ooxml/commit/229eafcd6f1bfab82c1aa7129144efcaaa70b623))
- **docx:** Disable formatting commands under formatting protection ([c0d1fbd](https://github.com/ChristopherVR/ooxml/commit/c0d1fbdf2ddd03ba50637b984166af13d65083e1))
- **docx:** Add Change Picture to Picture Format ([cf1e57c](https://github.com/ChristopherVR/ooxml/commit/cf1e57c4f5cd2d1cc0bcb3a81fd4b90a1257d820))
- **docx:** Add Compress Pictures to Picture Format ([73432b8](https://github.com/ChristopherVR/ooxml/commit/73432b84bb9cb56d6c4fcb27d1fb4395dc39e303))
- **pptx:** Add Minimum size to the Save as PDF options ([2c09b92](https://github.com/ChristopherVR/ooxml/commit/2c09b92c3e844a9174080e29e73ea15c9cdec304))
- **vba:** Read and write Range.Interior patterns and theme colors ([0a29140](https://github.com/ChristopherVR/ooxml/commit/0a29140020e32c0440ebd5c7bd8cf3c999453ba4))
- **vba:** Run common worksheet functions through the formula engine ([b6025fa](https://github.com/ChristopherVR/ooxml/commit/b6025fa478750420d9153263fbd881a367865bf0))
- **vba:** Move Excel worksheet functions and Interior to their own entry ([835c393](https://github.com/ChristopherVR/ooxml/commit/835c393a2610dc88f969ec680588e6ef58a4fde6))
- **vba:** Format characters of a cell with Range.Characters.Font ([58e7c9f](https://github.com/ChristopherVR/ooxml/commit/58e7c9f2183f63620c96dcb0cf965a04c076c715))
- **visio:** Run the validation rules a drawing carries ([24e313c](https://github.com/ChristopherVR/ooxml/commit/24e313cd6786cfd30b6a6602165f6a124fbf7e5c))
- **visio:** Check a drawing's own rules and save ignored issues ([038ae21](https://github.com/ChristopherVR/ooxml/commit/038ae216b4635c012e315c84199df6f64cbcc5c8))
- **pptx:** Keep new room media in the host's file storage ([1c7ae6e](https://github.com/ChristopherVR/ooxml/commit/1c7ae6e8a2bf56fbf56d668d45143db20d8a0229))

### Bug Fixes

- **docx:** Balance two-column text bands by Word's line weights ([9b06fbb](https://github.com/ChristopherVR/ooxml/commit/9b06fbb3d068a8163c121f0477b038f386df19f5))
- **docx:** Balance two-column text bands by Word's line weights ([d9fc9a5](https://github.com/ChristopherVR/ooxml/commit/d9fc9a54d9e5d3e52c1de806a8c5b90c9f396f22))
- **docx:** Grow a balanced text band by whole steps of its shortest line ([4d49011](https://github.com/ChristopherVR/ooxml/commit/4d49011279ab21cdb2c88ec35e877d320040c183))
- **docx:** Grow a stepped column band past tall keep groups ([1923810](https://github.com/ChristopherVR/ooxml/commit/19238107d4f3ecf111ebeaaca861bd92ff6d5fcc))
- **docx:** Balance column bands whose tables hold in-cell pictures ([9a7ad2c](https://github.com/ChristopherVR/ooxml/commit/9a7ad2c2f5ad194fd5322fc34584fdb9448898d9))
- **docx:** Keep in-cell picture rows whole while balancing columns ([0070163](https://github.com/ChristopherVR/ooxml/commit/007016315b05c09a8dbb6ed3b3a28700ad440884))
- **docx:** Link a table row to the next block through its first paragraph ([0c3080f](https://github.com/ChristopherVR/ooxml/commit/0c3080f1653c8282e0cd424c19f4f8d9bfe66f65))
- **docx:** Drop the unused cell index from the row keep filter ([cc942a2](https://github.com/ChristopherVR/ooxml/commit/cc942a2eff53d0ffeb834676efae81dcf0b793ed))
- **docx:** Link a table row whole through its first paragraph ([a6834c8](https://github.com/ChristopherVR/ooxml/commit/a6834c8d0e6cdd5e994ff6251977df8ae8d93267))
- **docx:** Reserve a double rule's nominal width in table rows ([e7a75fd](https://github.com/ChristopherVR/ooxml/commit/e7a75fdde53553cd6c30448e3705d0a9958ce8f2))
- **docx:** Keep a double rule's drawn width apart from its row room ([db084db](https://github.com/ChristopherVR/ooxml/commit/db084db01dc3ff3d5d3e0333e10c0ffbe2c87d1b))
- **docx:** Raise a box positioned far below its paragraph to the bottom margin ([1dbce1c](https://github.com/ChristopherVR/ooxml/commit/1dbce1c27ab573edc2bff01667283f4c1b60b6ba))
- **docx:** Decide a raised box's page fit with its siblings placed ([2e4dd14](https://github.com/ChristopherVR/ooxml/commit/2e4dd1453edb0fcf7a151182d5b7a200d3f514cd))
- **docx:** Keep the last footnote paragraph's space after in the note area ([aea6a1f](https://github.com/ChristopherVR/ooxml/commit/aea6a1f670544993309415e2a77e694b0b8a2607))
- **docx:** Fit a footnote's last line with its space after ([e87b3d8](https://github.com/ChristopherVR/ooxml/commit/e87b3d82db89b185a3a8deb3ba1f38e7d6a0c6e9))
- **docx:** Lay a symbol the font lacks out on the face Word draws it in ([cde23a1](https://github.com/ChristopherVR/ooxml/commit/cde23a146b72c4f713c91b19f13e8f8479f5e039))
- **docx:** Generate the symbol coverage table from the fonts' cmaps ([37b3b4b](https://github.com/ChristopherVR/ooxml/commit/37b3b4b9d434e5af948b57db782486a479c24906))
- **docx:** Narrow the symbol fallback to what Word 16.0.20625 draws ([c6c3635](https://github.com/ChristopherVR/ooxml/commit/c6c3635e743fe4e52eca39c193d5bacdc38862b7))
- **docx:** Lay emoji lines out on Segoe UI Emoji's Windows metrics ([77f6ad4](https://github.com/ChristopherVR/ooxml/commit/77f6ad4aa1c305f6f5010a5634542fe6a6f164be))
- **docx:** Keep emoji in a symbol font run in that font ([7c6da2d](https://github.com/ChristopherVR/ooxml/commit/7c6da2db8e31c6aa8e29b7fbdd448311e20d134d))
- **xlsx:** Truncate COMBINA arguments before combining ([4fb5bad](https://github.com/ChristopherVR/ooxml/commit/4fb5bad9384b5ae54088887f371247e242e825f3))
- **xlsx:** Enforce LCM result limit ([f549c44](https://github.com/ChristopherVR/ooxml/commit/f549c447be870a58d900ef790dd9edb270552d4c))
- **visio:** Recalculate TYPE guards when resizing local groups ([56fb920](https://github.com/ChristopherVR/ooxml/commit/56fb9200149f830b87b3671703625686631b6e2f))
- **visio:** Deduplicate line-jump searches to fit the byte budget ([e8f46a6](https://github.com/ChristopherVR/ooxml/commit/e8f46a658ee8d2eb8b140aa58fa64033e233a07d))
- **xlsx:** Reject text coefficients in SERIESSUM ([1729554](https://github.com/ChristopherVR/ooxml/commit/17295549280ea73fcef7623f57f2297c67560f0f))
- **visio:** Retain hidden ShapeSheet text for editing ([2408296](https://github.com/ChristopherVR/ooxml/commit/240829636414030d0b04928804d4be89b4737801))
- **docx:** End mail merge table formatting at implicit HTML boundaries ([f7e17c4](https://github.com/ChristopherVR/ooxml/commit/f7e17c40cf588fd2cf6a5373f49953f7ca0068c2))
- **pptx:** Tile embedded BMP slide backgrounds in SVG exports ([d96f485](https://github.com/ChristopherVR/ooxml/commit/d96f4857f549329725d9197cd0feb677e84cb523))
- **xlsx:** Tighten XIRR brackets for conventional positive returns ([3dc03c1](https://github.com/ChristopherVR/ooxml/commit/3dc03c11a9a5ab16c7fe1c1488ac0da8f6ddad38))
- **docx:** Match short day-period field pictures in Word ([07992b1](https://github.com/ChristopherVR/ooxml/commit/07992b100ca664111a85119867434c29dd0c488b))
- **xlsx:** Preserve hyperlinks across partial cell shifts ([8fd78f4](https://github.com/ChristopherVR/ooxml/commit/8fd78f4b9b9f64949e80741bfd72ade20dee8094))
- **docx:** Refresh custom date properties on Update Field ([481b921](https://github.com/ChristopherVR/ooxml/commit/481b921d4a4410a7c334e01fc2f879ff51170f33))
- **visio:** Compress shared pictures without changing other shapes ([b6dad24](https://github.com/ChristopherVR/ooxml/commit/b6dad240fa5250c3a783df3e131a0888c4289585))
- **xlsx:** Leave inserted cells outside ignored error ranges ([7733d2c](https://github.com/ChristopherVR/ooxml/commit/7733d2cf32898def0292c9ec764e6e2c643edb8e))
- **docx:** Size JPEG picture bullets from EXIF density ([c367e1f](https://github.com/ChristopherVR/ooxml/commit/c367e1f7a15a3caa7289cbbe67c0e5b8ed96d1ec))
- **visio:** Honor the ShapeSheet INDEX fallback ([2dfeaf2](https://github.com/ChristopherVR/ooxml/commit/2dfeaf2f200acdbccea0007262917488beb1d1c1))
- **xlsx:** Register encrypt workbook as the file.encrypt command ([3cb829d](https://github.com/ChristopherVR/ooxml/commit/3cb829d6a3bdefb9483b5b71444e7b6a6d02ffe8))
- **docx:** Resolve numeric page references in headers and footers ([176b2ea](https://github.com/ChristopherVR/ooxml/commit/176b2ea86d20c1090200f22a701183c39e75ae42))
- **docx:** Read a long line-spacing label in linear time ([744aa08](https://github.com/ChristopherVR/ooxml/commit/744aa080ecf2a4619dd8ad898c31467e60ef9a92))
- **pdf:** Export RankedPdfFontSet from the pdf/write entry ([cc71d68](https://github.com/ChristopherVR/ooxml/commit/cc71d68e939484858e685f1d06b296ce3d3ef0c2))
- **pptx:** Keep new media names distinct from mixed-case media parts ([bd03edf](https://github.com/ChristopherVR/ooxml/commit/bd03edf224cf8892f432ce109e17c0f6b42d274d))
- **pptx:** Save the background picture of a slide from another deck ([ad82a0c](https://github.com/ChristopherVR/ooxml/commit/ad82a0c05b3143e7bafedb092d9244fa69876d43))
- **visio:** Align inserted lists like Visio and scale gaps to paper ([a2c9e25](https://github.com/ChristopherVR/ooxml/commit/a2c9e257d932c8d7d2217d59b3aebc3daabc9ad7))
- **email:** Keep all rtf table text and describe rules exactly ([b64b162](https://github.com/ChristopherVR/ooxml/commit/b64b162a164ba98031e2c02b9443492a5512efc3))
- **docx:** Keep formula results that read other stories' bookmarks ([7c66943](https://github.com/ChristopherVR/ooxml/commit/7c66943502aa8b989c960dc439f90648a421cffa))
- **vba:** Step out to the caller from below 32 VBA frames ([be05020](https://github.com/ChristopherVR/ooxml/commit/be050207f79a9b033ebe402ff0eaade08865612e))
- **vba:** Evaluate VBA watches as the macro would ([75c3596](https://github.com/ChristopherVR/ooxml/commit/75c35966e000ecec9c259b6cd81f8b7bb0c1a95f))
- **docx:** Judge the net change under formatting protection ([b407d5c](https://github.com/ChristopherVR/ooxml/commit/b407d5c839b31a5462b128f7e9f0c1e723b71f87))
- **docx:** Let generated content keep its formatting when it is limited ([be18ab5](https://github.com/ChristopherVR/ooxml/commit/be18ab51d16fee17837ebe27e4280b8b2623ad65))
- **docx:** Announce each refused command under protection ([6859f1a](https://github.com/ChristopherVR/ooxml/commit/6859f1ae83efb2712b02ff49caa4260bcdd9295c))
- **visio:** Move stencil shapes in drawings with many instances ([2bdbc16](https://github.com/ChristopherVR/ooxml/commit/2bdbc1611252454b97e4660f40c8cb54567e5a7f))
- **visio:** Replace pin and size formulas on move and resize ([78dcdd9](https://github.com/ChristopherVR/ooxml/commit/78dcdd9451763d102b8adb299322aebb675cfc22))
- **visio:** Format shapes beside container and list lookups ([c3a6adc](https://github.com/ChristopherVR/ooxml/commit/c3a6adc9923af391fc05ea284a0763933be5febe))
- **visio:** Count unnamed theme reads beside container lookups ([07ce5ed](https://github.com/ChristopherVR/ooxml/commit/07ce5edde254788f5d7ae5340576faa900a6eecb))
- **visio:** Keep BOUND limits and resize over formulas by handle ([1846257](https://github.com/ChristopherVR/ooxml/commit/18462572b69bf5e88aff79664d388438feec2a53))
- **visio:** Count theme reads in stencil lookups and share name scans ([d5c5997](https://github.com/ChristopherVR/ooxml/commit/d5c5997494ee3f8c0bd427623c954157b9817a03))
- **visio:** Recalculate a handle resize like any other edit ([95790f8](https://github.com/ChristopherVR/ooxml/commit/95790f8d40e37e6ab7a96d46f56203165cfc3976))
- **drawingml:** Keep colour, orientation and profile when compressing ([2b8e9af](https://github.com/ChristopherVR/ooxml/commit/2b8e9af74fcc5efad11a8957213c4f15f9d17a45))
- **docx:** Keep changed, copied and protected pictures safe to save ([eea2a65](https://github.com/ChristopherVR/ooxml/commit/eea2a65e2886d772c44c9a0b8f5f6e8efe3da007))
- **drawingml:** Delete the cropped areas of turned photos ([6b53fba](https://github.com/ChristopherVR/ooxml/commit/6b53fba2e7d2158d4b11ded5b49bfa180cb3588f))
- **pptx:** Keep pictures sharp and small in Minimum size PDFs ([96cce43](https://github.com/ChristopherVR/ooxml/commit/96cce43f942a770e704b8bf9f7420909e8ffb027))
- **docx:** Give the new picture commands ribbon action ids ([d2eccf7](https://github.com/ChristopherVR/ooxml/commit/d2eccf75d66c8de88536eabc6e8ea62a9f89a9aa))
- **xlsx:** Ask when both sides type over the same text cell ([37e1a93](https://github.com/ChristopherVR/ooxml/commit/37e1a93bbf7200b13c5d5efdebbd78203066fca1))
- **vba:** Read ranges in worksheet functions and check them against Excel ([661eea3](https://github.com/ChristopherVR/ooxml/commit/661eea3b6fa3bb3ef37d4585417a75569fc32543))
- **xlsx:** Stop COMBIN, FACT and PERMUT loops at the first overflow ([c8af32e](https://github.com/ChristopherVR/ooxml/commit/c8af32e3d71d3789a8513a1cde1511423ef7d785))
- **vba:** Replace a gradient fill when Interior.Color is written ([33cc2ee](https://github.com/ChristopherVR/ooxml/commit/33cc2ee402d8b573a7c3452c5ac88088b9b2cff1))
- **vba:** Keep surrogate pairs whole in Characters and cap its runs at 1024 ([b4f25b3](https://github.com/ChristopherVR/ooxml/commit/b4f25b3682dc730740a7ab5c85451994e7dd529f))
- **vba:** Take each function's argument limit from Excel, pass Empty as blank ([29178e8](https://github.com/ChristopherVR/ooxml/commit/29178e89811bf9077c0ce4da0907320bd1444cb1))
- **xlsx:** Keep text in TEXT with an empty format ([d1aa015](https://github.com/ChristopherVR/ooxml/commit/d1aa0151a4b52b9c95c7613a517a5cf8bfe90fb3))
- **docx:** Check every run property that pasted text carries ([f9e8e2a](https://github.com/ChristopherVR/ooxml/commit/f9e8e2a6c9701619940a2728c7627319a44d71f4))
- **visio:** Compare by size before equality in formulas ([516c69f](https://github.com/ChristopherVR/ooxml/commit/516c69fb7bd853e7397ced4ebe30367f5c3e3a69))
- **visio:** Drop saved issues with the shapes they name ([23f639b](https://github.com/ChristopherVR/ooxml/commit/23f639ba1a95c9362cc99235b89bddadfd6e61cd))
- **visio:** Take a sign before ^ and ^ from the left ([ebb4c9f](https://github.com/ChristopherVR/ooxml/commit/ebb4c9f1e947ed9b3b389e1f553fc8d69c72a3f2))
- **docx:** Take a co-author's table edit in a guarded table ([875bca6](https://github.com/ChristopherVR/ooxml/commit/875bca67ebaaba863d0adc8f312ee6a48f9ee4da))
- **pptx:** Save alignment and spacing a paragraph declares itself ([506b6f4](https://github.com/ChristopherVR/ooxml/commit/506b6f41de7fc7d18e48d601c915121aac6869d6))
- **pptx:** Save only the edited keys on a selected paragraph ([ce09df2](https://github.com/ChristopherVR/ooxml/commit/ce09df2c8c0ff51eae1b323cb787b7c727ae1eed))
- **pptx:** Stop a stated placeholder transform inheriting rotation ([ea6005c](https://github.com/ChristopherVR/ooxml/commit/ea6005c561643e49e09f5db4c495fcde51866d10))
- **pptx:** Morph layout and master shapes in React and Vanilla ([4df77fb](https://github.com/ChristopherVR/ooxml/commit/4df77fb4b090588db0b0a88cf9f5999628fafc9c))
- **pptx:** Keep data URLs a room already holds as text ([c0407d5](https://github.com/ChristopherVR/ooxml/commit/c0407d58a2e1cf6eb5201386c33cdda519f7fd8e))
- **pptx:** Never re-share room media read from host storage ([5f713a4](https://github.com/ChristopherVR/ooxml/commit/5f713a4f7806450d4157e5c5ac38cb6df28307e3))

### Performance

- **visio:** Narrow dense vertical line-jump candidates by height ([186786c](https://github.com/ChristopherVR/ooxml/commit/186786cfed633f377a7d179722d82a57c06e68bb))
- **visio:** Share package relationship and media allocation writers ([cc786f8](https://github.com/ChristopherVR/ooxml/commit/cc786f8645c11f794c6c913cf2717864d6f39ca7))
- **visio:** Reuse package relationship writer for stencil changes ([17408b9](https://github.com/ChristopherVR/ooxml/commit/17408b96f2db61c6f9c3720d7cadc14025d1594b))
- **digest:** Compute the whirlpool table from its s-box ([8ba14a9](https://github.com/ChristopherVR/ooxml/commit/8ba14a90a56c07c993ddc30108af4666a6b0f63d))
- **pdf:** Rank the fonts of a static export once per family and style ([592e897](https://github.com/ChristopherVR/ooxml/commit/592e8972448e99689165a18dcaf00be7c68119c8))
- **docx:** Load formula result formats with the table references ([47466b1](https://github.com/ChristopherVR/ooxml/commit/47466b12eef1e5047c207f378c47860f41b84b89))
- **visio:** Load the flowchart lane commands on demand ([d9320f4](https://github.com/ChristopherVR/ooxml/commit/d9320f4ed52d1445e72c3dbcdab4c154dfd90979))
- **drawingml:** Share one PNG writer and load picture metadata lazily ([c9c1834](https://github.com/ChristopherVR/ooxml/commit/c9c1834bafcaac181776579653cc6c9a619bb627))
- **visio:** Load the edits of the validation part as one chunk ([9547f91](https://github.com/ChristopherVR/ooxml/commit/9547f91e1d20c86928482e2d5d903828d248d92a))

### Documentation

- Move area guidance into nested AGENTS.md files ([a641a2d](https://github.com/ChristopherVR/ooxml/commit/a641a2dd1030838f1bc50752dda7184d10684945))
- **docx:** Correct parity lines on fonts, RTL runs and Reset Picture ([3266fc7](https://github.com/ChristopherVR/ooxml/commit/3266fc73e12f29b6ddff5a679b6cae34f31bfd2e))

### Testing

- **docx:** Check footnote space after against a Word 16 probe ([2e6aac4](https://github.com/ChristopherVR/ooxml/commit/2e6aac4dd7ed48dc0aa1910fa7e1b2d4883aa76f))
- **pptx:** Verify the documented Narrow table cell margins ([1e8a10c](https://github.com/ChristopherVR/ooxml/commit/1e8a10ceb584a97e56d70827de2bddf8f4d1d5ef))
- **visio:** Preserve imported ordered-list category rules ([8a262a7](https://github.com/ChristopherVR/ooxml/commit/8a262a75f77dd5d84bf66540ec4cb67ffb2811ed))
- **xlsx:** Check inserted table column headers against the recording ([336aa2d](https://github.com/ChristopherVR/ooxml/commit/336aa2d6f0464c18d1c3472443eb5e7d559946dc))
- **pptx:** Pin what each Save as PDF option writes ([24954dc](https://github.com/ChristopherVR/ooxml/commit/24954dc36cfbea3c18ae97c0da5a501aa38724dd))
- **vba:** Match the Excel entry by import in the package smoke test ([67e9815](https://github.com/ChristopherVR/ooxml/commit/67e9815ead5276ffa447445cc9db44c5e1180111))
- **visio:** Record the rule check in the public surface ([799c484](https://github.com/ChristopherVR/ooxml/commit/799c484c5e8fbe13792e9af5297210bd0a257949))
- **visio:** Delete a flagged shape in the real editor ([1f8088e](https://github.com/ChristopherVR/ooxml/commit/1f8088e99667d7bc1761a15e79fcf5363cb17951))

### Styling

- Format the files oxfmt reports ([7c2e1c5](https://github.com/ChristopherVR/ooxml/commit/7c2e1c582d4749f241831ab18ee61d1c03461a0d))

## [2.21.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.21.0) - 2026-12-17

### Features

- **docx:** Insert a column left of a merged cell as word does ([b851ad3](https://github.com/ChristopherVR/ooxml/commit/b851ad3d90b2acd2ea1c2f4ed67315a65f02dae3))
- **docx:** Find in comments, story text boxes, find in and results ([d047799](https://github.com/ChristopherVR/ooxml/commit/d047799e38bc3f047364f9ae5210443a93594981))
- **visio:** Set arrowheads back on routed and curved lines ([7971329](https://github.com/ChristopherVR/ooxml/commit/7971329eea7f07a2593767e637b576540b462ff2))
- **visio:** Read and write the check diagram validation part ([1698890](https://github.com/ChristopherVR/ooxml/commit/169889075caf45dff3da8121ad86e5fbc179387d))
- **pptx:** Add gradient galleries, stop brightness and picture tiling ([3c355c3](https://github.com/ChristopherVR/ooxml/commit/3c355c361a89c69ca407257e636a22ec9b956b5e))
- **email:** Print floats, flex rows, dashes, backgrounds and rowspans ([b8221fb](https://github.com/ChristopherVR/ooxml/commit/b8221fb75cb900b136e83e711f3928dea4ba5c62))
- **docx:** Localize clock field designators and default pictures ([3a1bea5](https://github.com/ChristopherVR/ooxml/commit/3a1bea511316f10caedc492d36bc28e920bf4d11))
- **docx:** Add new label and details to word label options ([7a9907f](https://github.com/ChristopherVR/ooxml/commit/7a9907f4abb1ad799e9403c6c13cb8ca7cf7f4c2))
- **xlsx:** Reach Excel's LAMBDA depth and match more XIRR cases ([e09e7af](https://github.com/ChristopherVR/ooxml/commit/e09e7af1bc4ae6412f6e158959146e99fb7f89d1))

### Bug Fixes

- **visio:** Keep untouched path commands when setting arrowheads back ([a90417b](https://github.com/ChristopherVR/ooxml/commit/a90417b0d42a8a4787df16c367f22c153d41b363))
- **diagram:** Save SmartArt Right to Left as the root dgm:dir ([d07ccc5](https://github.com/ChristopherVR/ooxml/commit/d07ccc57114ff426d6b6d0959673988d61071227))

### Testing

- **chart:** Pin source sheet formulas on structural chart data edits ([54115f3](https://github.com/ChristopherVR/ooxml/commit/54115f3f32856ac555c2029752686da58b06adab))
- **pptx:** Add construct-level edit evidence for 20 constructs ([7215980](https://github.com/ChristopherVR/ooxml/commit/721598042e6e0a27e01531e283928d4cd12e9fcb))

## [2.20.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.20.1) - 2026-12-16

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))
- Bring the product and shared pages in line with the code ([16a608b](https://github.com/ChristopherVR/ooxml/commit/16a608bb34dd1ce54ccef70f811a1a1cc50f7bb4))

## [2.20.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.20.0) - 2026-12-16

### Features

- **docx:** Let hosts allow run formatting inside content-locked controls ([d55ccca](https://github.com/ChristopherVR/ooxml/commit/d55ccca2e19e29b2aa4595a19d4cffdcdf267491))
- **collab:** Sync edits over a host-owned immutable base ([4deb4ec](https://github.com/ChristopherVR/ooxml/commit/4deb4ecd866f0f9d7e1d7ae0891df3877fa1e690))
- **pptx:** Open host-owned sessions over immutable deck overlays ([21bb1dd](https://github.com/ChristopherVR/ooxml/commit/21bb1ddf92a8bf1a87820aab68d25f2bc54036a6))
- **vba:** Support Excel change events, Word editing, Basic hosts and modeless forms ([b8a5617](https://github.com/ChristopherVR/ooxml/commit/b8a561745a2966d48eed6bbf84c0bcbeb6b53d0f))
- **docx:** Track single column changes in compared tables ([8f46454](https://github.com/ChristopherVR/ooxml/commit/8f4645434e6fb090c05c662cda1b450dbb401c8c))
- **pptx:** Follow WordArt arcs in headless SVG exports ([55b897d](https://github.com/ChristopherVR/ooxml/commit/55b897dbadfafb6a0ef2ace11582cdf02950c712))
- **vba:** Route modal form interaction through the active worker run ([7e0af30](https://github.com/ChristopherVR/ooxml/commit/7e0af300a0fefb04440bb3a7a8cb43182e084ddb))
- **ods:** Retain explicitly selected Basic modules on save and reopen ([c1bfbe7](https://github.com/ChristopherVR/ooxml/commit/c1bfbe7703e227a382fe7557ce3441465accd185))
- **vba:** Run modal forms and change handlers with interpreter 0.2.77 ([1b76b82](https://github.com/ChristopherVR/ooxml/commit/1b76b823daca8ed5c14352c5aca0735bd2ff6c5c))
- **vba:** Load selected OpenDocument Basic modules across local libraries ([5c8ca37](https://github.com/ChristopherVR/ooxml/commit/5c8ca37d2fe916223587ab76df3f879e811a311e))
- **vba:** Navigate Calc used areas and filter Excel ranges with SpecialCells ([d8504f3](https://github.com/ChristopherVR/ooxml/commit/d8504f389d5163db514596550a1eb6480df8ebc3))
- **vba:** Add Word Find and Replace and editable Writer paragraphs ([a803663](https://github.com/ChristopherVR/ooxml/commit/a803663cb2985b401c386c649b84d79a6a927296))
- **vba:** Search PowerPoint text ranges and navigate Impress slides ([61a1148](https://github.com/ChristopherVR/ooxml/commit/61a114834602dafffaf5bfcacbc9d472968861d9))
- **vba:** Run selected plain Basic modules and support Writer text search ([3d91201](https://github.com/ChristopherVR/ooxml/commit/3d9120114ac37ce204d658a732af0a88e2a3aa6e))
- **vba:** Resolve library-qualified calls between selected Basic modules ([15ed903](https://github.com/ChristopherVR/ooxml/commit/15ed903fc032a156d236ddcdd832126aaa4ddc94))
- **xlsx:** Control PivotChart field buttons by role ([453d566](https://github.com/ChristopherVR/ooxml/commit/453d5664c8ed98661d28eecc350c4153a7b8f9ff))
- **vba:** Dispatch Excel selection and sheet activation events ([4f98c3b](https://github.com/ChristopherVR/ooxml/commit/4f98c3b4e4e9c4fd29895055d2057c9025a18a90))
- **vba:** Navigate and edit rectangular Word and Writer table cells ([17b4413](https://github.com/ChristopherVR/ooxml/commit/17b4413d823c541979d95ffb47607b2c43f6ac6b))
- **xlsx:** Route local edits and selection changes to enabled VBA handlers ([ef63d2e](https://github.com/ChristopherVR/ooxml/commit/ef63d2e91323b469e120831687a7d1a35cbfad8e))
- **vba:** Use runtime object assignments for plain Basic modules ([46e74c7](https://github.com/ChristopherVR/ooxml/commit/46e74c776ba1a12740646a2f02a369f91bbbeb6b))
- **xlsx:** Notify VBA once per sheet for committed cell batches ([1f77382](https://github.com/ChristopherVR/ooxml/commit/1f77382ee3f1bad8aaab4385346f4d12aeb93886))
- **vba:** Support local UNO records for selected LibreOffice Basic projects ([52da9cd](https://github.com/ChristopherVR/ooxml/commit/52da9cd7eaba0cc8e945ff318a8170dec6823041))
- **vba:** List and preview selected OpenDocument Basic modules without execution ([59e84b5](https://github.com/ChristopherVR/ooxml/commit/59e84b5881cda87b285052f16a8df9fd0b0f0a60))
- **vba:** Expose Office UserForm layouts through the project model ([33f9586](https://github.com/ChristopherVR/ooxml/commit/33f95865657ca0b58ca3e8db92abec162187b253))
- **excel:** Support live INDEX references, lookups and conditional worksheet functions ([8b1dc3f](https://github.com/ChristopherVR/ooxml/commit/8b1dc3f45dc96f56c2cd40a71ec8f8b85afe1298))
- **vba:** Run embedded modal and modeless UserForms in the editors ([d9efa09](https://github.com/ChristopherVR/ooxml/commit/d9efa09269c0de7b3c53a6e25c56db9fc25edf20))
- **vba:** Preview and run selected Calc and Writer modules with consent ([53fdcc5](https://github.com/ChristopherVR/ooxml/commit/53fdcc5846a9e454d12dbbcd404352aed8ccf67b))
- **excel:** Format cells from VBA with protection and undo ([73a9004](https://github.com/ChristopherVR/ooxml/commit/73a9004ee7480f4d5d053953ce3e75c5201cb1f0))
- **pptx:** Render WordArt envelopes in headless SVG exports ([2b4b0a4](https://github.com/ChristopherVR/ooxml/commit/2b4b0a4417e47ee69306e7a9fd07bf513c27a714))
- **xlsx:** Refresh combination pivot charts by series name ([5dc2180](https://github.com/ChristopherVR/ooxml/commit/5dc2180933b48c8a7bfd67be0c357874e8d5dea5))
- **pptx:** Open Impress text frames and run selected Basic modules ([8dcb35f](https://github.com/ChristopherVR/ooxml/commit/8dcb35fa00b9a6ff1adbf4800ab5d6abc5e33235))
- **excel:** Honor workbook save and close events after macro consent ([9cc51af](https://github.com/ChristopherVR/ooxml/commit/9cc51af98e7a2b9733ef5c8de1c8ac5f0c6d258c))
- **excel:** Filter visible ranges and preserve ByRef and binary data in macros ([ec935c5](https://github.com/ChristopherVR/ooxml/commit/ec935c51a9e853d3ac7efc6211bd3d2751a723a8))
- **word:** Format text from Word and Writer macros ([22bd6c9](https://github.com/ChristopherVR/ooxml/commit/22bd6c9d2cc49f829b0eb43f62f493acea4d6c56))
- **calc:** Edit cell formatting and preserve automatic ODS text color ([eb9904b](https://github.com/ChristopherVR/ooxml/commit/eb9904bf0b20087ec41b6d75d0839b57a9100a68))
- **word:** Support paragraph alignment and spacing in Word and Writer macros ([c12af27](https://github.com/ChristopherVR/ooxml/commit/c12af27bfb6b383097007828d7fcebfc739b3e99))
- **vba:** Add opt-in worker debugging and match Basic colors and Double precision ([7779e55](https://github.com/ChristopherVR/ooxml/commit/7779e55cb50d4f3c1972684b03c45dd785433b01))
- **pptx:** Edit character fonts from PowerPoint and Impress macros ([d0b0038](https://github.com/ChristopherVR/ooxml/commit/d0b0038be2e2c7ceddc80502bbb0a7df273f748d))
- **word:** Navigate and edit merged table cells in Word macros ([d3cdc65](https://github.com/ChristopherVR/ooxml/commit/d3cdc652286e3305eb5c262edc6ce24b25c8bf16))
- **word:** Resolve Writer cell names and row spans across merged tables ([b116493](https://github.com/ChristopherVR/ooxml/commit/b116493bcfa4c3665bfd17a55115826700095101))
- **word:** Merge and split table cells through undoable macro edits ([da0b69a](https://github.com/ChristopherVR/ooxml/commit/da0b69a31605d0e5c6cac8befe6c892e2fef9190))
- **xlsx:** Paint picture effects and compound worksheet frames ([6113b40](https://github.com/ChristopherVR/ooxml/commit/6113b400f195dcbc565e26eb30ff623a46d0567b))
- **visio:** Compress and auto balance embedded pictures ([a167e4b](https://github.com/ChristopherVR/ooxml/commit/a167e4b62ab02548f5c9f32b57e3db478c6d0fac))
- **pptx:** Size selected shapes in one undo step ([dacbd22](https://github.com/ChristopherVR/ooxml/commit/dacbd22c94062d5614f3b5dd4b5c3f1859c9b0dc))
- **xlsx:** Edit equations inside nested drawing groups ([1f09c4d](https://github.com/ChristopherVR/ooxml/commit/1f09c4d35c8c062c2b9eee518258956fab5c6ad8))
- **pptx:** Edit elements, series and chart types from Chart Design ([5deb71f](https://github.com/ChristopherVR/ooxml/commit/5deb71f2252846249389a37b33fae49b1de26b95))
- **xlsx:** Refresh pivot chart series and category levels ([0d9f326](https://github.com/ChristopherVR/ooxml/commit/0d9f3264fffcfde16596dc410b7e169dc5daa0ac))
- **docx:** Edit picture styles and adjustments from the Word ribbon ([bfcee12](https://github.com/ChristopherVR/ooxml/commit/bfcee12dbf59a9ab71b378231277a7d3b67ce0df))
- **xlsx:** Add local sheet links to binary workbook formulas ([6b0c6bf](https://github.com/ChristopherVR/ooxml/commit/6b0c6bfa4455611007776cc650e1259fcd696057))
- **docx:** Compare Word documents from Review and export tracked changes ([332b7bc](https://github.com/ChristopherVR/ooxml/commit/332b7bcfc410aaee1dfe8fcb5ae4e53f2336528d))
- **visio:** Create ordered lists from selected shapes ([2c9275e](https://github.com/ChristopherVR/ooxml/commit/2c9275e4455915bd6de17f1b1cc0978bcda3a2fd))
- **xlsx:** Activate local actions on group members and pivot charts ([d2c6695](https://github.com/ChristopherVR/ooxml/commit/d2c6695626284e570366a74cd9e65a7a4d3ff42d))
- **writer:** Navigate, merge and split table cells with Basic cursors ([87370d8](https://github.com/ChristopherVR/ooxml/commit/87370d88bae5dd1671de861462e90241e29fa0c5))
- **vba:** Dispatch control events for VBA writes and check box changes ([ef7d6f7](https://github.com/ChristopherVR/ooxml/commit/ef7d6f7bfdc71a8d379cfa10f20e6abe8a10972b))
- **word:** Handle collapsed font changes in Word and Writer cursors ([074070b](https://github.com/ChristopherVR/ooxml/commit/074070b0e1281f00d923afd2b4db098f65422310))
- **vba:** Inspect six more form controls and format Word table ranges ([ca9b579](https://github.com/ChristopherVR/ooxml/commit/ca9b579a41f54360cc38c8991b583348246f68f0))
- **docx:** Mark Print Layout tracked text with its revision id ([c0bd1e8](https://github.com/ChristopherVR/ooxml/commit/c0bd1e8e0ac0c82d47a6ab502bf22ab327edee10))
- **docx:** Narrow a paragraph reveal target to a span of its text ([e1ec172](https://github.com/ChristopherVR/ooxml/commit/e1ec17206dc48ab0bb16ba2274df17d15fe7a915))

### Bug Fixes

- **xlsx:** Reject logical QUOTIENT arguments like Excel ([fde7d36](https://github.com/ChristopherVR/ooxml/commit/fde7d365db7b8b621f57f011608be5e55da428b9))
- **docx:** Format fields in content-locked controls, never hidden text ([b0b8f6b](https://github.com/ChristopherVR/ooxml/commit/b0b8f6b1c60cdefe17a9d300c971a3b38b2e238b))
- **docx:** Track formatting of fields and notes in content-locked controls ([ffb243b](https://github.com/ChristopherVR/ooxml/commit/ffb243bb882a8a7f16daf91adb42e4ff529da6a6))
- **collab:** Reject truncated overlay history on restore ([0b91bf9](https://github.com/ChristopherVR/ooxml/commit/0b91bf90f26ddbadd4edab7addc470444e332d19))
- **collab:** Reopen overlays after concurrent initialization ([f79e22e](https://github.com/ChristopherVR/ooxml/commit/f79e22ee2572b0f35e34dfa55399448666314a44))
- **pptx:** Align overlay awareness with the provider client ([49b9467](https://github.com/ChristopherVR/ooxml/commit/49b94677c017e390543ad295cffbea0f8b542775))
- **pptx:** Render base pictures locally and share overlay dependencies ([be39c70](https://github.com/ChristopherVR/ooxml/commit/be39c702b1274e94c3d0fb0c25998b6a2a27e361))
- **xlsx:** Match the native Excel GCD input boundary ([ecc9dcf](https://github.com/ChristopherVR/ooxml/commit/ecc9dcfbce411ecf6091d0d8804e4cd252731e2e))
- **docx:** Match text box fallback links by target ([#1128](https://github.com/ChristopherVR/ooxml/issues/1128)) ([8a147fe](https://github.com/ChristopherVR/ooxml/commit/8a147fe04d871701f896261116d1e7bc25b0722f))
- **docx:** Honour one-sided text wrapping around pictures ([d5fe500](https://github.com/ChristopherVR/ooxml/commit/d5fe500140f32a5ccb20d989dafd80fde19f39ff))
- **visio:** Match drag previews to dynamic connector glue ([3072046](https://github.com/ChristopherVR/ooxml/commit/30720469b5a15d34ba6ea6647ed45d7c5552e3bf))
- **xlsx:** Keep mixed-size stacked text inside PDF cells ([dbecd95](https://github.com/ChristopherVR/ooxml/commit/dbecd956a5891ba6ab000196eff69dbdfaa0fb2d))
- **docx:** Draw nested legacy EQ fields in print layout and PDF ([ebf06fe](https://github.com/ChristopherVR/ooxml/commit/ebf06fe8e6c2ae85ea7dcb07318f94ba86ce3117))
- **pptx:** Resolve shared chart copies after slide deletion ([aee34f7](https://github.com/ChristopherVR/ooxml/commit/aee34f79523225ea31d95d42bbcb5311c3d61a49))
- **visio:** Preserve hatch fills and gradient opacity in pdf exports ([ed8733e](https://github.com/ChristopherVR/ooxml/commit/ed8733e8409c97e7237c54997f3eadc2ab9715d5))
- **docx:** Size AutoFit row gaps and negative indents like Word ([7847fea](https://github.com/ChristopherVR/ooxml/commit/7847fea980c5b384d04399022f7cae5e25e2a343))
- **visio:** Follow connectors glued directly to local groups ([bf81862](https://github.com/ChristopherVR/ooxml/commit/bf818623cf8e02b659263d10e457680bffe39bd1))
- **docx:** Preserve styled ruby edits and distribute guide text ([b18398a](https://github.com/ChristopherVR/ooxml/commit/b18398acb9f1e0137445272d8be693631f8bc0fb))
- **pptx:** Retain empty Impress text placeholders in shape order ([427ddd2](https://github.com/ChristopherVR/ooxml/commit/427ddd2b79ecf7e62f359fafc20df0c1a28bc891))
- **docx:** Target merged cells across Print Layout rows and pages ([c57de13](https://github.com/ChristopherVR/ooxml/commit/c57de13d2ada8b07e98fe3126587dfddb11be168))
- **visio:** Keep picture adjustments in print snapshots ([6c2aea6](https://github.com/ChristopherVR/ooxml/commit/6c2aea619365cd65f43327156cce35f1e85ce24b))
- **docx:** Position floating drawings in Draft and Web Layout ([ef7e590](https://github.com/ChristopherVR/ooxml/commit/ef7e59036dc1e1a5fad79f3e8e2f7b6383ba1f96))
- **visio:** Separate parallel connectors on floating sides ([4aa9f7e](https://github.com/ChristopherVR/ooxml/commit/4aa9f7e3a7d9f58cd341acef4b2d2382f45ab1d1))
- **pptx:** Reload Pareto bins and verify fresh chart templates in PowerPoint ([f7656f4](https://github.com/ChristopherVR/ooxml/commit/f7656f40081aa0be0e4e08d631f12e256763b8b4))
- **visio:** Reroute equivalent custom connector transforms ([98c437b](https://github.com/ChristopherVR/ooxml/commit/98c437b64f0bfc8abc469f6ab3bb6e8f9a9ebdd7))
- **visio:** Attach connectors to fixed points on local groups ([dc834c5](https://github.com/ChristopherVR/ooxml/commit/dc834c58a56f50e6dd30e0d52c14bdeb1d3cbd53))
- **visio:** Route connectors between grouped shapes ([73cfbe3](https://github.com/ChristopherVR/ooxml/commit/73cfbe395a037961af7b2f0f5afe66bde0391ffb))
- **docx:** Expose picture format commands to ribbon customization ([ddb4e87](https://github.com/ChristopherVR/ooxml/commit/ddb4e871c9262a5d09c87de1883c3707312f1803))
- **xlsx:** Refresh binary formulas with relocated calculation caches ([29c2acc](https://github.com/ChristopherVR/ooxml/commit/29c2accdb92830478324d6bd7c545903c091f836))
- Set Excel frame dimensions through the DOM and narrow Visio picture types ([d44d0c5](https://github.com/ChristopherVR/ooxml/commit/d44d0c5ae2799567cd09156a530615fb67af4d53))
- **pptx:** Skip unstyled runs when checking edited character formatting ([918bd2f](https://github.com/ChristopherVR/ooxml/commit/918bd2f9d80b9ab3cfa441e9b3ec7cd550a1c8dd))
- **pptx:** Resolve ooxml-core/math in the relaxed pptx project ([f51e81e](https://github.com/ChristopherVR/ooxml/commit/f51e81e698b55019b5aebed9ad1555943ed9869a))
- **ui:** Refresh the element manifest and export lists for new commands ([b687793](https://github.com/ChristopherVR/ooxml/commit/b687793ed304c30e85fb947fdee4fabd129f1a06))

### Refactor

- **visio:** Drop parameter properties read only in constructors ([754553c](https://github.com/ChristopherVR/ooxml/commit/754553c9ed7dfadf7c40652d3b5f6b23dd174502))

### Testing

- **vba:** Validate worksheet fixture rows before writing cells ([fc209b8](https://github.com/ChristopherVR/ooxml/commit/fc209b8f65a33d2592f0b0be68eba924c2db4135))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([5b47e1f](https://github.com/ChristopherVR/ooxml/commit/5b47e1f68b5574b63774d7ca11467335429996b4))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 6 updates ([129a94c](https://github.com/ChristopherVR/ooxml/commit/129a94cc493484b0e3de25768f53a3b765cb1a02))
- **pptx:** Sync concurrent overlay initialization fix from #1111 ([268f044](https://github.com/ChristopherVR/ooxml/commit/268f044c40408cf507e79f352ac802789e698f99))

## [2.19.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.19.0) - 2026-12-14

### Features

- **docx:** Keep control formatting when filling a document again ([9b57b3d](https://github.com/ChristopherVR/ooxml/commit/9b57b3d9f68355e2c1bc8efd879f3b895100e5e1))

### Bug Fixes

- **docx:** Keep only the formatting a control's whole value shares ([aafc472](https://github.com/ChristopherVR/ooxml/commit/aafc47209e778764d5f7be15eb6e32327120fee7))
- **docx:** Drop removed formatting and skip HTML values on refill ([9660e45](https://github.com/ChristopherVR/ooxml/commit/9660e451e49195ae12327b217fddd13720158268))
- **docx:** Match a refilled table emptied of controls to its template ([948687e](https://github.com/ChristopherVR/ooxml/commit/948687e02eaecf58151efa369635ddc79e6aad54))
- **docx:** Sync text box fallbacks that differ only in bookmark ids ([fba195f](https://github.com/ChristopherVR/ooxml/commit/fba195fcdaf083ebca98be6223ae3e85a1cd696c))
- **docx:** Keep empty marks in place when a strip beside text boxes fits ([65df71d](https://github.com/ChristopherVR/ooxml/commit/65df71dfbaf122b89c3e2ef63bc18c1e005b86b2))
- **docx:** Leave a row whose first cell starts a merge unlinked ([4002214](https://github.com/ChristopherVR/ooxml/commit/40022149acbc07a13876948c7a8e6a41fa27536f))
- **docx:** Measure an office font the browser lacks with its generic family ([9988e8c](https://github.com/ChristopherVR/ooxml/commit/9988e8ceb613843d002f04a97abafcc2defc01ec))
- **docx:** Keep word's latin default faces out of right-to-left text ([1e98753](https://github.com/ChristopherVR/ooxml/commit/1e987532b05cd1d0d5c535c25ba59ce97c6aee7e))
- **docx:** Clear only earlier legacy floating tables with spacing after ([b6d55ee](https://github.com/ChristopherVR/ooxml/commit/b6d55eee26a15556927cee1d6380f488be8cae4a))
- **docx:** Take text box fallback bookmark ids from the part allocator ([998e002](https://github.com/ChristopherVR/ooxml/commit/998e00249b1412b80015996e1cec922b9fbadaec))
- **docx:** Match compare text box fallbacks that differ only in ids ([383e749](https://github.com/ChristopherVR/ooxml/commit/383e74945b59817a67bd9855484310f940890ea3))
- **docx:** Match Word Find white-space runs ([62d744e](https://github.com/ChristopherVR/ooxml/commit/62d744e21e1f6f5de8787cc17d3de1fb82673c5d))
- **xlsx:** Reject boolean FACTDOUBLE arguments ([67aa65d](https://github.com/ChristopherVR/ooxml/commit/67aa65d646c740e80a0e9fa97ca09ee4f04d50d8))
- **docx:** Move a keep-with-next chain on in its own cell ([e8f95f3](https://github.com/ChristopherVR/ooxml/commit/e8f95f36534466803e119d58939bd9f388d1f812))
- **docx:** Write the tab after any list label as an Arial space ([e83ed32](https://github.com/ChristopherVR/ooxml/commit/e83ed32cb421702bc9c5c6c78fd86548e5d3517a))
- **docx:** Estimate right-to-left text in a missing font as Arial ([ffd731c](https://github.com/ChristopherVR/ooxml/commit/ffd731c05df181d33041ab1f50e96d2db2c276ae))
- **text:** Measure Roboto with its own advance widths ([e3de780](https://github.com/ChristopherVR/ooxml/commit/e3de780426c08d38853547355e71dc7e687e9bd9))
- **docx:** Measure Symbol bullets at Symbol's widths ([1cd55ce](https://github.com/ChristopherVR/ooxml/commit/1cd55ce05fdb91df96747bd67e196698f28f3b7d))
- **docx:** Support Word numeric tab find and replace ([b4f1fbf](https://github.com/ChristopherVR/ooxml/commit/b4f1fbf6b156f89918e66438f1e7a3922d55ef72))
- **xlsx:** Match Excel ROMAN formatting variants ([c5c9aa8](https://github.com/ChristopherVR/ooxml/commit/c5c9aa8421a88b961d7b3915a045dc311dd044dc))
- **docx:** Make Word bracket keys change font by one point ([92ccf11](https://github.com/ChristopherVR/ooxml/commit/92ccf117981016233227e3fecc17c9110a05cc0b))
- **pptx:** Preserve explicit Bold Off in table headers ([cfc755a](https://github.com/ChristopherVR/ooxml/commit/cfc755ac38c312a8b165a2353381bf9fac96705f))
- **xlsx:** Keep TRUNC zero beyond finite precision ([641d1da](https://github.com/ChristopherVR/ooxml/commit/641d1da77427ad992593c4951a94d4450e707549))

### Chores

- **deps-dev:** Bump @types/node ([ff60ade](https://github.com/ChristopherVR/ooxml/commit/ff60adeedf93e81347beed867b40b3a00ba1bd24))

## [2.18.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.18.0) - 2026-12-13

### Features

- **docx:** Draw one decoration box per line, or one block box ([06b0ae5](https://github.com/ChristopherVR/ooxml/commit/06b0ae545c9fd7868dd954cdabe20312a3dfb1d8))
- **docx:** Fill merge fields whose result spans blocks ([b7d7178](https://github.com/ChristopherVR/ooxml/commit/b7d717854f08b53e52c643358a30b3ab8b8a30af))
- **docx:** Materialize the native List Bullet style ([9da2bfc](https://github.com/ChristopherVR/ooxml/commit/9da2bfceb54163c98d27336b59f8795518e098bf))
- **docx:** Materialize Word List Bullet 2 through 5 ([3d74c99](https://github.com/ChristopherVR/ooxml/commit/3d74c994bb48146e38ad48dbc5fad3272f1916b7))
- **docx:** Materialize Word plain List styles ([8b5593f](https://github.com/ChristopherVR/ooxml/commit/8b5593f5e7b897831873f2867f1fb357c613bc35))
- **docx:** Materialize Word mention character styles ([d75de34](https://github.com/ChristopherVR/ooxml/commit/d75de34e5584345367619d44d928b05b291be510))
- **pptx:** Export named custom shows to PDF ([38c75da](https://github.com/ChristopherVR/ooxml/commit/38c75da0a7177847fa60e040f525af807e9ace05))
- **docx:** Materialize the native Smart Link character style ([86909e0](https://github.com/ChristopherVR/ooxml/commit/86909e0d9800026910a77cfb8fed1beb87f72f02))
- **vba:** Preserve project edits and extend Office object support ([3d5e2e3](https://github.com/ChristopherVR/ooxml/commit/3d5e2e3ac94b85dd227b47db8deba631fd986bc0))
- **xlsx:** Protect add-ins and extend binary and ODS editing ([c671f95](https://github.com/ChristopherVR/ooxml/commit/c671f959d1ecd33f657a69b586b7a515d2a9529b))
- **docx:** Keep formatting and annotations through document edits ([343625a](https://github.com/ChristopherVR/ooxml/commit/343625afe3e205326eb1585383c48e72456bce7f))
- **visio:** Expand drawing edits and retain diagram dependencies ([39713bc](https://github.com/ChristopherVR/ooxml/commit/39713bc40e551894360417809e4531f535d4f3e6))
- **pptx:** Preserve embedded files and expand export options ([3e12831](https://github.com/ChristopherVR/ooxml/commit/3e12831a184d89eff7819ad1dbcf3e603a9b95ad))
- **automation:** List and remove word fields whose result spans blocks ([ae5d377](https://github.com/ChristopherVR/ooxml/commit/ae5d3779097d0116e9698a0a00a88ae7f1383af8))
- **docx:** Materialize the native Smart Hyperlink character style ([8f1686f](https://github.com/ChristopherVR/ooxml/commit/8f1686f7a87b40297acc88238182ce8da99dbb4b))
- **docx:** Paint gradient, texture and picture page backgrounds ([853d1f8](https://github.com/ChristopherVR/ooxml/commit/853d1f807301ef7841f23427d9e2d31e1e635407))
- **pptx:** Write by-paragraph builds as one effect per paragraph ([f1caa2b](https://github.com/ChristopherVR/ooxml/commit/f1caa2b6caee750fd4c4ce45e53204525d46409a))
- **docx:** Draw the shapes laid over a chart ([4dcd6d1](https://github.com/ChristopherVR/ooxml/commit/4dcd6d151ed9bdcb56cce987186e41b6e9fec843))
- **xlsx:** Draw the shapes laid over a chart ([3c5d0c3](https://github.com/ChristopherVR/ooxml/commit/3c5d0c37377942080f28241c83f5048abd540241))
- **docx:** Paint pattern page backgrounds ([0f789d4](https://github.com/ChristopherVR/ooxml/commit/0f789d442c6ce6a13412f0a9b0c34ff4ad455ebd))
- **docx:** Name field dates in the result run's language ([de8ce6b](https://github.com/ChristopherVR/ooxml/commit/de8ce6bac20c0b805fa9b5b9a3c672bd3bba2f16))
- **docx:** Show document variables in DOCVARIABLE fields ([a449204](https://github.com/ChristopherVR/ooxml/commit/a4492049feaeee304352fa8b9374dd86f39e779a))
- **docx:** Apply number pictures to numeric DOCPROPERTY fields ([3b93be4](https://github.com/ChristopherVR/ooxml/commit/3b93be42a001475680ff9239dc08d5f1219877da))
- **docx:** Resolve PAGEREF \p and mid-paragraph bookmark pages ([c4291f3](https://github.com/ChristopherVR/ooxml/commit/c4291f34ffe413d224bb2540e82c33fca8f5feac))
- **ui:** Add Character Border to Word's Home tab ([3897ad0](https://github.com/ChristopherVR/ooxml/commit/3897ad030b06bc2d96c81a3b7ae22aea45a73290))
- **ui:** Add a Shading drop-down to PowerPoint's Table Design tab ([a060148](https://github.com/ChristopherVR/ooxml/commit/a060148f50402acb073e33110384786d330ade39))
- **pptx:** Save a changed first slide number ([a53ee44](https://github.com/ChristopherVR/ooxml/commit/a53ee44ba8e5a415888f2b064a94f9c62a6bbdaf))
- **docx:** Set table alignment in Table Properties ([c0b1a11](https://github.com/ChristopherVR/ooxml/commit/c0b1a117e48ab44ba6ab389a39c8a3df29a0bc6d))
- **docx:** Find and replace em and en dashes ([0f31fb5](https://github.com/ChristopherVR/ooxml/commit/0f31fb596b78eda65eb20a53a9cd26599725dcbe))
- **docx:** Format english dollar text in formula fields ([3f3255f](https://github.com/ChristopherVR/ooxml/commit/3f3255f7960efd42e3d5a5d65b3af72c4c5a5447))

### Bug Fixes

- **docx:** Reveal and decorate a block control around a table whole ([bf5d74c](https://github.com/ChristopherVR/ooxml/commit/bf5d74c9014ad924f47eb027095cfd0bcf458273))
- **pdf:** Keep the soft mask of a JPEG image as PNG alpha ([ad41e0c](https://github.com/ChristopherVR/ooxml/commit/ad41e0c265076875a4bb339c8e8a24163d08c534))
- **pptx:** Keep path-number digits out of optional regexp groups ([ce663e6](https://github.com/ChristopherVR/ooxml/commit/ce663e62d6fb5e37620cac844f31ae0d50cdd481))
- **docx:** Mark tracked text in print layout with draft view classes ([3d59a84](https://github.com/ChristopherVR/ooxml/commit/3d59a847dcae204005aa18e0fa1e8d060a071bb6))
- **docx:** Mark deleted and inserted drawings in print layout ([c2e3f8b](https://github.com/ChristopherVR/ooxml/commit/c2e3f8be5caef93bc0dc4d78abaffe5fe93c575b))
- **xlsx:** Preserve finite IMDIV quotients at extreme scales ([d93f4d8](https://github.com/ChristopherVR/ooxml/commit/d93f4d88fa5d21aeae2418b90abbfc2a0c732ee3))
- **xlsx:** Reject oversized complex text in IMREAL and IMAGINARY ([3730caa](https://github.com/ChristopherVR/ooxml/commit/3730caa07e35b59182e55b27253b272d5fa4b2f6))
- **xlsx:** Preserve finite real integer powers in IMPOWER ([5ab597b](https://github.com/ChristopherVR/ooxml/commit/5ab597bb40b4ff3ab975c1e2af74419ddf6a8a1b))
- **xlsx:** Preserve small IMCONJUGATE coefficients ([ac4adea](https://github.com/ChristopherVR/ooxml/commit/ac4adea83e4e5ae970b6af10ff9515d4cb01e3c2))
- **visio:** Recalculate TIMEVALUE with an omitted locale ([58a753c](https://github.com/ChristopherVR/ooxml/commit/58a753ca2f7da23ca0d2eaa4be133eef1c819731))
- **docx:** Preserve native behavior for three legacy built-in styles ([e5dd5da](https://github.com/ChristopherVR/ooxml/commit/e5dd5daa60528a6fd0a0427264eaf163bdf075c1))
- **xlsx:** Match Excel complex subtraction precision ([ac3ab7a](https://github.com/ChristopherVR/ooxml/commit/ac3ab7aa59666dd10f4b57ceecb60dcadd7fd175))
- **pptx:** Keep detached connector ends detached after save ([5032725](https://github.com/ChristopherVR/ooxml/commit/50327251886f7a8de0991808a8de2df928f30eca))
- **docx:** Materialize hidden legacy HTML form styles ([a4d60f5](https://github.com/ChristopherVR/ooxml/commit/a4d60f5ce009e2ae9e3180bbad6b8c06fd51762b))
- **xlsx:** Match Excel precision in complex sums ([566a8e0](https://github.com/ChristopherVR/ooxml/commit/566a8e0e0e0063bfbb11c2fb989caeffb1612bcf))
- **pptx:** Preserve pictures copied into a slide template ([8cf969e](https://github.com/ChristopherVR/ooxml/commit/8cf969e38c9f0e160537f62afe04b1f6f501b0e4))
- **visio:** Recalculate fixed-width ISO ShapeSheet dates ([dd8bf1a](https://github.com/ChristopherVR/ooxml/commit/dd8bf1a0bc1bce84bec44aad73612ee6bbe4691d))
- **xlsx:** Respect IMSUM intermediate overflow errors ([b2bea7b](https://github.com/ChristopherVR/ooxml/commit/b2bea7b6ff9014109e229313be3d99a1f836955c))
- **docx:** Materialize the native List Number style ([93d5683](https://github.com/ChristopherVR/ooxml/commit/93d56832294b5e79426903cef6ce00a5ee0167f9))
- **pptx:** Preserve SVG pictures copied into slide templates ([f3cf035](https://github.com/ChristopherVR/ooxml/commit/f3cf03584deec6a897fc4cca179f3de2f16bff51))
- **visio:** Recalculate ISO dates with verified locale IDs ([8b7371d](https://github.com/ChristopherVR/ooxml/commit/8b7371d5e9ad6858d8abf078a6cbb819aef2aaf0))
- **docx:** Materialize the numbered list style family ([a1af7b9](https://github.com/ChristopherVR/ooxml/commit/a1af7b9c5894d4096d5a2b41959d71091ad7d5c7))
- **xlsx:** Stop IMPRODUCT at intermediate overflow ([c97442b](https://github.com/ChristopherVR/ooxml/commit/c97442b786b4803514510855c79d02a2ef573c5e))
- **visio:** Recalculate year-first dates with explicit locales ([abdcffd](https://github.com/ChristopherVR/ooxml/commit/abdcffdc87250b3f02d7de86d2185481d9e5322b))
- **pptx:** Keep SVG-only pictures copied into slide templates ([fc37e38](https://github.com/ChristopherVR/ooxml/commit/fc37e3815f979ba34d330b0f428ecf3c09eee302))
- **xlsx:** Apply Excel text coefficient bounds in IMABS ([d156a6f](https://github.com/ChristopherVR/ooxml/commit/d156a6f9957280c10e180f589e16d1fd44ccec76))
- **pptx:** Save slide jumps in master and layout edits ([2c20597](https://github.com/ChristopherVR/ooxml/commit/2c205970e21fa05c075e32b9f24913dd3ba01d0a))
- **visio:** Discard proven ISO fractional seconds ([3edbbba](https://github.com/ChristopherVR/ooxml/commit/3edbbba55fc414a6388e6b4988fdc78a1c23edb5))
- **xlsx:** Preserve Excel add-ins through edits and saves ([5322e49](https://github.com/ChristopherVR/ooxml/commit/5322e4916fdc2fca9a7868c4ec241b455a972260))
- **xlsx:** Protect VBA and add-ins when saving OpenDocument copies ([44015ff](https://github.com/ChristopherVR/ooxml/commit/44015ffff12bdacf59fa14d35c499abad4482c14))
- **docx:** Undo delayed comment changes with their text edit ([77c4bc8](https://github.com/ChristopherVR/ooxml/commit/77c4bc842f7cd5c5b1887ece382e36306db524bd))
- **xlsx:** Match Excel IMARGUMENT text coefficient bounds ([e05656e](https://github.com/ChristopherVR/ooxml/commit/e05656e6b000fb1637fd979a2304bdd9173f5559))
- **visio:** Recalculate year-first dates with AM and PM ([3f35491](https://github.com/ChristopherVR/ooxml/commit/3f354913e80cbd7cbcaed5ecb58d0b9dbb27dd8f))
- **xlsx:** Match Excel positive real IMSQRT range ([6c8715e](https://github.com/ChristopherVR/ooxml/commit/6c8715e1894a9249a8420bdfa1b9bb6aae688850))
- **visio:** Parse year-first meridiem dates with known locales ([5e09c56](https://github.com/ChristopherVR/ooxml/commit/5e09c56c6bea16ba18aa68aa1a194e6d36cebac5))
- **xlsx:** Match Excel negative real IMSQRT ([13a225b](https://github.com/ChristopherVR/ooxml/commit/13a225b08aab010fd1efa87b6034ebd316f3dbd0))
- **visio:** Recalculate numeric ShapeSheet DATE rollover ([940f649](https://github.com/ChristopherVR/ooxml/commit/940f6494f47ecbee7749f0b22235a93fb0046420))
- **xlsx:** Match Excel IMEXP coefficient range ([3d2ce4a](https://github.com/ChristopherVR/ooxml/commit/3d2ce4aaa0d7311129d65ff3fe0dae536d6e70a0))
- **opc:** Preserve Office formats and VBA project identity on save ([e6a6bd0](https://github.com/ChristopherVR/ooxml/commit/e6a6bd09f89d7486f7df2274ca4f66c44b8ab957))
- **chart:** Keep chart caches and workbooks in step on save ([fd81498](https://github.com/ChristopherVR/ooxml/commit/fd81498c93ff86d0a8ed45adedca3f2e94102611))
- **docx:** Repair note numbers, text box compare and stale fallbacks ([32cfc52](https://github.com/ChristopherVR/ooxml/commit/32cfc523167859341181f368fd93988f1d36f7f8))
- **xlsx:** Restore edge inserts, moved charts and xlsb pane flags ([63f8cc1](https://github.com/ChristopherVR/ooxml/commit/63f8cc15c7e0d6e54f7079efe20955f50357121e))
- **visio:** Allow master edits on drawings that use the master ([6174f08](https://github.com/ChristopherVR/ooxml/commit/6174f0864f2e0e2c549e701f813791f0571aa9cf))
- **drawingml:** Remove polynomial backtracking from vml parsers ([20406ae](https://github.com/ChristopherVR/ooxml/commit/20406ae823ef17c117d134a8672694d3b0c91f60))
- **diagram:** Import opc helpers directly so the bundle assigns them ([b3ab099](https://github.com/ChristopherVR/ooxml/commit/b3ab099935e80e138678d108958df9b439023f37))
- **chart:** Bound row alignment for whole-column ranges ([d5d5d37](https://github.com/ChristopherVR/ooxml/commit/d5d5d37d1ecd225032a3fc242b416bcfc341fd6b))
- **pptx:** Declare pdf export signatures with the public pdf types ([f265c02](https://github.com/ChristopherVR/ooxml/commit/f265c02aa6595ca2209db4576bdc2d117076b867))
- **docx:** Retain the legacy form compatibility notice prefix ([1ecfdb6](https://github.com/ChristopherVR/ooxml/commit/1ecfdb6a2614fa06bf2bd475451c53238eba4b36))
- **docx:** Show native names for four built-in reference styles ([69373d4](https://github.com/ChristopherVR/ooxml/commit/69373d44a339898a1c5e24eb1525bc2594854a2d))
- **xlsx:** Retain pictures in Excel-created ODS files ([4520d46](https://github.com/ChristopherVR/ooxml/commit/4520d4603d408c295045251098af7b470cca9148))
- **pptx:** Apply slide background color effects during PDF export ([b24e3d0](https://github.com/ChristopherVR/ooxml/commit/b24e3d027c7733cd1be1bc7af9140c00169ae1b9))
- **visio:** Preserve visible VSD labels and deliberate paragraph breaks in binary copies ([3037e93](https://github.com/ChristopherVR/ooxml/commit/3037e93eaf3c71ba083217093cf3d34f4de5f359))
- **pptx:** Escape clipboard hyperlink attributes ([9178df9](https://github.com/ChristopherVR/ooxml/commit/9178df96222265a604fb3f21a6790ab096df079c))
- **xlsx:** Preserve worksheet note print settings across ODS and XLSX ([0238bc0](https://github.com/ChristopherVR/ooxml/commit/0238bc08dd10e2ae4c1e2b29f45d7fc17d765a31))
- **visio:** Match ShapeSheet mixed-clock meridiem ([1634cd6](https://github.com/ChristopherVR/ooxml/commit/1634cd647eacc25845eea552cdc5fb3d7da2def7))
- **pptx:** Print handout master artwork in headless PDF ([104eb22](https://github.com/ChristopherVR/ooxml/commit/104eb22a48c1ac5fc3d18c3888c5cd068e9ae949))
- **opc:** Scan strict markup in linear time ([0ecd40f](https://github.com/ChristopherVR/ooxml/commit/0ecd40f44e8158ab7f499c87eb6e8200459b095a))
- **ui:** Allow only data, blob and http(s) sources for pptx media ([0e1b913](https://github.com/ChristopherVR/ooxml/commit/0e1b9136ed86aeef2e30e8a76b37f9f2b7820361))
- **xlsx:** Preserve ODS first-page print headers and footers ([945ef83](https://github.com/ChristopherVR/ooxml/commit/945ef837d1036b29bb58ed5e604d5ac9c8895dfa))
- **docx:** Preserve ordinary hyperlinks when converting legacy Word documents ([79a693f](https://github.com/ChristopherVR/ooxml/commit/79a693fb0067e26dbf7d3ffbaa237b171513a020))
- **pptx:** Respect Notes Master artwork visibility in PDF ([dd53bc5](https://github.com/ChristopherVR/ooxml/commit/dd53bc5dc467644925cc59401d64ddeceabdcdc1))
- **visio:** Honor verified locale IDs on ShapeSheet clocks ([760d9f3](https://github.com/ChristopherVR/ooxml/commit/760d9f3be90be67cc3acc724ae1f9a0fc720e7e0))
- **xlsx:** Preserve ODS print header and footer margins ([c90889e](https://github.com/ChristopherVR/ooxml/commit/c90889ed77a24783a3529b24845274e85a8b6ac8))
- **docx:** Scale resized PNG picture bullets as Word does ([e952583](https://github.com/ChristopherVR/ooxml/commit/e95258378cd3033dd1298b241b7fac8f02e15f24))
- **visio:** Preserve calendar semantics of standalone clocks ([af3fb46](https://github.com/ChristopherVR/ooxml/commit/af3fb46ed464dc66618d84045e48ff67afc434f1))
- **ci:** Resolve OPC from source in unbuilt core checks ([dcc912c](https://github.com/ChristopherVR/ooxml/commit/dcc912cf370f50e3ce4b06c4497da66eafa647d1))
- **docx:** Scale resized GIF picture bullets as Word does ([1912315](https://github.com/ChristopherVR/ooxml/commit/1912315779607b7d757fdc9074b28617ca5d9c44))
- **pptx:** Keep local notes-page artwork separate ([a584c5f](https://github.com/ChristopherVR/ooxml/commit/a584c5f36e58938e4fb4cd046a203d05d468a89f))
- **xlsx:** Preserve linked formula edits in native binary workbooks ([b9a73aa](https://github.com/ChristopherVR/ooxml/commit/b9a73aaea5ec6558235ef8443e8bd7b6677c83bd))
- **visio:** Evaluate bounded FORMATEX length pictures ([76d5203](https://github.com/ChristopherVR/ooxml/commit/76d520330f1bc4352c1ec031d64306956e66dc1e))
- **docx:** Honor JFIF density in resized picture bullets ([e6ee647](https://github.com/ChristopherVR/ooxml/commit/e6ee647227a488ab7e634e19fd57c584bc1be7fe))
- **pptx:** Drop cleared table cell margins and direction on save ([36222a7](https://github.com/ChristopherVR/ooxml/commit/36222a74ac2da8aa1ce2709e05a630ed60173c58))
- **pptx:** Drop removed table cell diagonals on save ([783ed68](https://github.com/ChristopherVR/ooxml/commit/783ed687d5c0ef2c0278819eb0f058511851b218))
- **pptx:** Save a changed 1904 date system on a loaded chart ([c1cb89a](https://github.com/ChristopherVR/ooxml/commit/c1cb89a0261b12c0b3d9a5ed1180c720a4b831c0))
- **xlsx:** Match Excel IMEXP angle limits ([8c56ade](https://github.com/ChristopherVR/ooxml/commit/8c56ade4e0eadd0577c8cd3f1859e93bd02d7feb))
- **docx:** Normalize page gradient SVG dimensions ([9773296](https://github.com/ChristopherVR/ooxml/commit/97732963e3feadbc616fe2b6bc5c26d9657ba4fe))
- **pptx:** Include embedded notes-page pictures in PDF ([d0af1da](https://github.com/ChristopherVR/ooxml/commit/d0af1dab3676c4465ddbac49f94df498ac0b9e1f))
- **visio:** Read saturation and luminosity from explicit RGB ([eb5f3db](https://github.com/ChristopherVR/ooxml/commit/eb5f3db80f4c9170e32a27285c0a1f384d80d873))
- **docx:** Omit empty Word date field day periods ([a0541da](https://github.com/ChristopherVR/ooxml/commit/a0541dae614ad6a04dad28fbd82153c5097b8756))
- **visio:** Honor omitted FIND formula options ([3931678](https://github.com/ChristopherVR/ooxml/commit/3931678c290cb1192516c86a128673a4747522ae))
- **xlsx:** Preserve print titles in OpenDocument workbooks ([5e602ab](https://github.com/ChristopherVR/ooxml/commit/5e602ab86cbfaf11908e8a9fc0836ed398103300))
- **drawingml:** Keep rectangular gradient images inline ([b3ec72b](https://github.com/ChristopherVR/ooxml/commit/b3ec72badc7f83bc3e51203a3d3f0d22af146007))
- **docx:** Preserve underline patterns in review comments ([27cba3e](https://github.com/ChristopherVR/ooxml/commit/27cba3e2d617365103259bdf3a9f2bb35fb0e8d9))
- **pptx:** Round-trip group accessibility text ([bc16d2d](https://github.com/ChristopherVR/ooxml/commit/bc16d2d7873f3f69aa25bed422814a0e2b52a1b9))
- **visio:** Retain vector lengths in ShapeSheet MAGNITUDE ([d976e2b](https://github.com/ChristopherVR/ooxml/commit/d976e2b8a222e5a3f79472cda6468090ff57c261))
- **docx:** Inspect body text hidden by character styles ([ca918c7](https://github.com/ChristopherVR/ooxml/commit/ca918c7d736aa9b6660454ef247689b8f9606851))
- **xlsx:** Honor Excel cell error settings in print ([b3f3373](https://github.com/ChristopherVR/ooxml/commit/b3f3373d0bb23826ac1713250573b7a4a02ad8cf))
- **pptx:** Round-trip chart title italics ([9b49469](https://github.com/ChristopherVR/ooxml/commit/9b494695a9ae784b77e95c8e06b7509796b42b02))
- **docx:** Keep line spacing for large symbol fields ([327b56a](https://github.com/ChristopherVR/ooxml/commit/327b56a9f18beb1e9e83e1efc21a624e4898bf5b))
- **xlsx:** Report Excel CELL number format metadata ([5f149e7](https://github.com/ChristopherVR/ooxml/commit/5f149e7679d593f0a48458d12734bb6424487b55))
- **pptx:** Save edited table cell text anchors ([9906f34](https://github.com/ChristopherVR/ooxml/commit/9906f3499956d80cd885db303f07457795f9fe3c))
- **visio:** Use absolute ShapeSheet SIGN fuzz ([c48c264](https://github.com/ChristopherVR/ooxml/commit/c48c2646f368cc5c811275d96a23709e26bced9b))
- **docx:** Report missing document variables on field update ([3d350e8](https://github.com/ChristopherVR/ooxml/commit/3d350e8b62a2450f03d9038e8318020baaa792d2))
- **xlsx:** Match Excel NUMBERVALUE separator parsing ([341b9bf](https://github.com/ChristopherVR/ooxml/commit/341b9bfe66f55b9f64259449a96e9f3160873754))
- **pptx:** Retain explicit zero text column gaps ([9e44f30](https://github.com/ChristopherVR/ooxml/commit/9e44f3012607e76a2899574fc02f767beaa74697))
- **visio:** Handle invariant ShapeSheet STRSAMEEX width flags ([014f09a](https://github.com/ChristopherVR/ooxml/commit/014f09af0fc364d6a372910306aaff110cc7cce6))
- **pptx:** Retain instant authored fades ([b30aa0c](https://github.com/ChristopherVR/ooxml/commit/b30aa0c57cee7d755d8a6a01541e866a970b4adc))
- **xlsx:** Match Excel text function count boundaries ([6cd7263](https://github.com/ChristopherVR/ooxml/commit/6cd7263818f742469987d85caf05a70ac2c88c1e))
- **visio:** Follow literal local ShapeSheet categories ([9ae5131](https://github.com/ChristopherVR/ooxml/commit/9ae51310cbd9f85ac4e6e3126f18323d4ada47e6))
- **xlsx:** Use the workbook calendar for DAYS validation ([75be96a](https://github.com/ChristopherVR/ooxml/commit/75be96a3c6e5556cd2d8b01ea2a04072ad6faadc))
- **visio:** Support ShapeSheet INDEX list delimiters ([d63a23e](https://github.com/ChristopherVR/ooxml/commit/d63a23ecae825241db5a506973017ef432fa552c))
- **xlsx:** Match Excel SHEET and SHEETS argument errors ([55117f4](https://github.com/ChristopherVR/ooxml/commit/55117f4a669d28370a615111277ea8f08d7a1bca))
- **visio:** Parse explicit locale DAYOFYEAR dates ([421de80](https://github.com/ChristopherVR/ooxml/commit/421de803eae6e12543b4670f3b4440f7d29aaee2))
- **xlsx:** Match Excel signed TIME normalization ([5795d1b](https://github.com/ChristopherVR/ooxml/commit/5795d1b427ddd907e3b63bfdd44309888e1a4005))
- **visio:** Evaluate explicit RGB hue ([15fc842](https://github.com/ChristopherVR/ooxml/commit/15fc84257ff0151589ca4ab042e45e2731417cbc))
- **docx:** Count word typographic spaces as characters ([07d8d03](https://github.com/ChristopherVR/ooxml/commit/07d8d03325073c26044ed4019cb32ef8081801fb))
- **drawingml:** Write gradient numbers as numbers ([7830552](https://github.com/ChristopherVR/ooxml/commit/78305529ee14db2a02077a8f68224a15a65a04a9))
- **core:** Keep finite number serialization internal ([70ebafe](https://github.com/ChristopherVR/ooxml/commit/70ebafefdda3fda9d9a766b9703fea5609e3d302))

### Performance

- **pptx:** Read Math.imul once in the slide fingerprint hasher ([772dcf8](https://github.com/ChristopherVR/ooxml/commit/772dcf81412c90e993ee3550705143d1be1daf6a))
- **automation:** List fields whose result spans blocks in linear time ([e53d184](https://github.com/ChristopherVR/ooxml/commit/e53d184bf9904ffd9858fdd7624be370de11e73c))
- **opc:** Share word-at-a-time equality for media parts ([5f077b7](https://github.com/ChristopherVR/ooxml/commit/5f077b7045bd2d19af7bbc0965070df802ce0910))
- **core:** Use native base64 encoding when available ([b649fea](https://github.com/ChristopherVR/ooxml/commit/b649feaa7fc3dae9a222fcdc278339f03bb2d6e6))
- **drawingml:** Read chart drawing shapes without the SmartArt engine ([93ad896](https://github.com/ChristopherVR/ooxml/commit/93ad8963ef464330353b625b3fa9f183e8ae2dd8))
- **pdf:** Isolate JPEG metadata from PNG decoding ([ca452d9](https://github.com/ChristopherVR/ooxml/commit/ca452d95e063e8828c34be6b01c0abc7dbc7442f))
- **opc:** Avoid a redundant raster Blob copy ([3d69328](https://github.com/ChristopherVR/ooxml/commit/3d693282a2ee317277896951630ed1d1acbe1be0))
- **drawingml:** Reuse PNG scanline buffers ([e5b82a4](https://github.com/ChristopherVR/ooxml/commit/e5b82a4354e2bf69993f951bf1e0001d956bf5ab))
- **xlsx:** Reuse padded blank rows during CSV export ([c2ac3eb](https://github.com/ChristopherVR/ooxml/commit/c2ac3eb47e2c04a148bc6a56f6e5f4e148ee650c))
- **xlsx:** Resolve direct filter colours once per style ([679f54d](https://github.com/ChristopherVR/ooxml/commit/679f54dadde62e0db820a07c172992e37733b794))
- **xlsx:** Index merged rows during column AutoFit ([58c131b](https://github.com/ChristopherVR/ooxml/commit/58c131b568a54df227320c55fc387cc4744cc45d))
- **xlsx:** Stream stored cells during Find All ([ae438cc](https://github.com/ChristopherVR/ooxml/commit/ae438cc9e694150341b30b9e18c3e5f640a38cf2))

### Refactor

- **xlsx:** Make guarded scans visible to code scanning ([7de8781](https://github.com/ChristopherVR/ooxml/commit/7de878175b8e997529f76e409c86109963001ebb))

### Testing

- **pptx:** Verify layout ordering survives a slide master rename ([f775a64](https://github.com/ChristopherVR/ooxml/commit/f775a64ece14eb21ac00027a50abaef1e7a08b2a))
- **visio:** Load chart engine before creating embedded chart fixtures ([01c28c3](https://github.com/ChristopherVR/ooxml/commit/01c28c36a67a673c157571f0bcc962267168ad48))
- **visio:** Verify edited macro drawings and templates in Visio ([6d9880e](https://github.com/ChristopherVR/ooxml/commit/6d9880edd1d07f12bcdfde61d5d6a0ad92145241))
- **pptx:** Assert PDF image bytes before decoding ([759059f](https://github.com/ChristopherVR/ooxml/commit/759059f5ddec41ad2ee41c7e60cee600c44b3e30))
- **pptx:** Exercise a native embedded Excel workbook ([5b85eea](https://github.com/ChristopherVR/ooxml/commit/5b85eea7fca7a7cb92feea58bacb2e1f20742225))
- **docx:** Cover w:shadow on table, cell and page borders ([97b7964](https://github.com/ChristopherVR/ooxml/commit/97b7964230fd1d40714b9964b5effab16afcb1bb))
- **visio:** Cover page duplication and enable it in the tab menu test ([fd7cc21](https://github.com/ChristopherVR/ooxml/commit/fd7cc218328509d727b97cdf6fc6485e912826bc))
- **pptx:** Prove unknown elements and shape properties survive a save ([e44afc4](https://github.com/ChristopherVR/ooxml/commit/e44afc4df82de031b01695b5bc70ac018159171c))
- **docx:** Cover editing existing comment text ([21b88dd](https://github.com/ChristopherVR/ooxml/commit/21b88dd52bb033356c30b16f0f36880382b94c5d))
- **pptx:** Prove animation targets and triggers survive a save ([96b5f73](https://github.com/ChristopherVR/ooxml/commit/96b5f73519bdb5d0c40a0670a0b365cde14cfbd2))
- **pptx:** Prove follow-text bullets and fills survive a save ([9fceca3](https://github.com/ChristopherVR/ooxml/commit/9fceca305ff4fcfaadd63bf8dd63d0057edb95b9))
- **pptx:** Prove placeholders and show settings survive a save ([91a5f6f](https://github.com/ChristopherVR/ooxml/commit/91a5f6f0c2e62835089f375fcfcbfbe8c12e1dff))
- **pptx:** Prove chart-space settings survive a chart edit ([9281eab](https://github.com/ChristopherVR/ooxml/commit/9281eab4e709e7549931bc1e170b0227dae790fc))
- **pptx:** Prove 3D gap depth and SmartArt settings survive a save ([dfa0082](https://github.com/ChristopherVR/ooxml/commit/dfa0082f1dde38bcd1fb0e3aaab16944f92dee63))
- **pptx:** Prove the last unassessed constructs survive a save ([baf70b4](https://github.com/ChristopherVR/ooxml/commit/baf70b437ced4a964caa088c5325f68a789badf3))
- **pptx:** Add edit evidence for colour choices and rounded corners ([f7710b7](https://github.com/ChristopherVR/ooxml/commit/f7710b73f44e93c02aa7bb0da5defc3f67032038))
- **pptx:** Add edit evidence for gradient shades ([a82540e](https://github.com/ChristopherVR/ooxml/commit/a82540e4c46eddfb8a1ae949bd07ff072925ac16))
- **pptx:** Add edit evidence for push, triggers and layout ids ([0c56b48](https://github.com/ChristopherVR/ooxml/commit/0c56b48826ed92b1eafe9fd71bdf0aba4e8276de))
- **pptx:** Assess placeholder edits as partial ([4fc806f](https://github.com/ChristopherVR/ooxml/commit/4fc806fcead46a9acbff5623a5094a555e92f0e7))
- **pptx:** Assess picture tile and stretch edits as partial ([26f0707](https://github.com/ChristopherVR/ooxml/commit/26f0707e03a89dc9ec33a091327917a673dd856e))
- **pptx:** Add edit evidence for table style diagonals and bevels ([edac68f](https://github.com/ChristopherVR/ooxml/commit/edac68f9e937e8533ade8b54c581e5fa79591d27))
- **pptx:** Add edit evidence for preferRelativeResize ([04a885c](https://github.com/ChristopherVR/ooxml/commit/04a885cceba278bd9c4a0103f6ea1d93be62e9ce))
- **docx:** Escape dash code points in Find regressions ([f8321b0](https://github.com/ChristopherVR/ooxml/commit/f8321b0fde6b84fc59a6078be24e3e605deb0cc0))

### Styling

- **drawingml:** Format the vml path tokenizer ([57003d6](https://github.com/ChristopherVR/ooxml/commit/57003d6b1318d073fd6a719913f7010e37e7ec25))

## [2.17.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.17.0) - 2026-12-11

### Features

- **docx:** Shade the content controls a reader can type in ([04d1740](https://github.com/ChristopherVR/ooxml/commit/04d1740488bfa8769ade5e69a50e71f7c5ca21d2))
- **docx:** Hyphenate French text with the French patterns ([3917731](https://github.com/ChristopherVR/ooxml/commit/3917731cb8efbad74f44eebb1b60e62a80a94c75))
- **docx:** Let hosts limit who accepts and rejects tracked changes ([61f5c77](https://github.com/ChristopherVR/ooxml/commit/61f5c77978f9e21865d5dfa348aa67fe31d84266))
- **docx:** Export projectMerge from the mail merge entry point ([b019425](https://github.com/ChristopherVR/ooxml/commit/b0194254a3de40eccee8070a9fcb8520013e8864))
- **docx:** Report the selection in automation positions ([2b31dcd](https://github.com/ChristopherVR/ooxml/commit/2b31dcd6cf061113161652a131e2cd165ee2d6b3))
- **docx:** Fill in nine legacy Word paragraph styles ([1b502d4](https://github.com/ChristopherVR/ooxml/commit/1b502d47fc888aba01c808f5c1ac3688caa32334))
- **docx:** Add field shading and host decorations to the editor ([76d4809](https://github.com/ChristopherVR/ooxml/commit/76d48091294c572026ec3bc45928a4220ec834d4))
- **docx:** Give complex fields a fieldInstanceId ([10f1de9](https://github.com/ChristopherVR/ooxml/commit/10f1de9f19beadf8feb686d60704de1d2994607f))
- **docx:** Materialize four Word correspondence styles ([40a4dd6](https://github.com/ChristopherVR/ooxml/commit/40a4dd60914dcb3a9fc304d029dafcd2112e27e6))
- **teams:** Render numbered Markdown lists ([5d594a9](https://github.com/ChristopherVR/ooxml/commit/5d594a938d7237255a52529a48442608c89ec716))
- **pptx:** Move slide layouts within a master gallery ([3a272df](https://github.com/ChristopherVR/ooxml/commit/3a272dfabd729fff15999b0fffa4e52e930a0470))

### Bug Fixes

- **docx:** Compare the text of a text box that only changed position ([dd0cfb2](https://github.com/ChristopherVR/ooxml/commit/dd0cfb2702418cb2e859b9acd3a72cf2247ac71c))
- **docx:** Keep distT/distB clear around wrapped pictures in the body ([5e953a6](https://github.com/ChristopherVR/ooxml/commit/5e953a6d5597e41d8e7c2c8650984041860792b9))
- **docx:** Wrap to unedited polygons and step lines past a contour ([7389481](https://github.com/ChristopherVR/ooxml/commit/7389481e785583bff36abf60947065c2376412fb))
- **docx:** Keep the space before a line pushed below a floating table ([0900b3f](https://github.com/ChristopherVR/ooxml/commit/0900b3f7e80c9cfe9f89897222496ceaf001b823))
- **docx:** Keep an empty paragraph's mark beside a picture with an 18 pt side ([57aa70f](https://github.com/ChristopherVR/ooxml/commit/57aa70f933392a6e1f1cef31d0e5c5f0d75ab59b))
- **docx:** Keep the space before below a cell's own picture ([6ef1d7e](https://github.com/ChristopherVR/ooxml/commit/6ef1d7e37748cd6036bf0233e71dfd1b04fd102e))
- **docx:** Keep a picture that rises over earlier text where its anchor first put it ([f3d30f3](https://github.com/ChristopherVR/ooxml/commit/f3d30f36d65570ded697084a51eca82ff71579de))
- **docx:** Let text be typed beside a picture or equation in a paragraph with opaque runs ([e14c71a](https://github.com/ChristopherVR/ooxml/commit/e14c71af07d7c60b1c1cd35a13e018f5b387a64e))
- **docx:** Reserve a footer as tall as its page-anchored floating table ([9d480fc](https://github.com/ChristopherVR/ooxml/commit/9d480fcb54a585953c51596b81ab6da543d61cbb))
- **docx:** Lay a footer out around tables floating against the page ([550f12d](https://github.com/ChristopherVR/ooxml/commit/550f12d02c7abd29f4892a0feb59dfd41d806787))
- **docx:** Rejecting a deletion in the editor leaves the insertion under it ([20e8d0b](https://github.com/ChristopherVR/ooxml/commit/20e8d0b50e057958baa11fa9ffbf77e7abcf4e69))
- **docx:** Let Reject All take an atom restored to its insertion ([8da90e9](https://github.com/ChristopherVR/ooxml/commit/8da90e9a1750015c8cdad954874a626e20deafba))
- **docx:** Count page-anchored pictures in vertically centred content ([31eb05b](https://github.com/ChristopherVR/ooxml/commit/31eb05b57306b509c89447b0a9a522d51c3199e7))
- **docx:** Keep a floating table pinned when it overlaps the table above ([0b7aecb](https://github.com/ChristopherVR/ooxml/commit/0b7aecbf661d49e3e26deba2158281cd0ebbd7b9))
- **docx:** Keep paragraphs that only lost empty runs in the editor as they were ([b06406f](https://github.com/ChristopherVR/ooxml/commit/b06406fa1b5c102dbe71b5c83988910abb460ed8))
- **docx:** Drop only source empty runs and keep run metadata ([ad946a9](https://github.com/ChristopherVR/ooxml/commit/ad946a94f5f3a55d5866fb7b8ef2bca12abac302))
- **docx:** Splice beside comment range edges written between blocks ([98e5982](https://github.com/ChristopherVR/ooxml/commit/98e5982dcc3b003816c4937b195ce763a2e74ff1))
- **docx:** Splice an edit inside a block content control ([928fbf4](https://github.com/ChristopherVR/ooxml/commit/928fbf454fa321a6a891d423563a9889c07afdfc))
- **docx:** Splice paragraphs added or removed in the body ([bfb92af](https://github.com/ChristopherVR/ooxml/commit/bfb92af048a7d52d32a7d64d08dd14b04400fd19))
- **docx:** Give a spliced save the bookmark ids of the whole body ([5b48441](https://github.com/ChristopherVR/ooxml/commit/5b484416b76a32bf165b83cf94238f9b3ef9fee8))
- **docx:** Rewrite only the typed paragraph inside a block control ([6ad2365](https://github.com/ChristopherVR/ooxml/commit/6ad2365786924f293fb2507a5cd68e25ce59e7e5))
- **docx:** Keep the source bytes beside a spliced paragraph ([35e9feb](https://github.com/ChristopherVR/ooxml/commit/35e9febf8e24688accd0b242fa7b8247810b713a))
- **docx:** Splice the body after a header or footer edit ([6dc4a83](https://github.com/ChristopherVR/ooxml/commit/6dc4a8357f26dbdef1fb0d788383fb66d4003d5f))
- **docx:** Keep the bytes of the untouched runs of a typed paragraph ([e9b6406](https://github.com/ChristopherVR/ooxml/commit/e9b640680bd8385bd4b7e4ea149fcd908764535d))
- **docx:** Splice a body or a part with CR LF line ends inside it ([21cba05](https://github.com/ChristopherVR/ooxml/commit/21cba053c8c8148434a67b62198936851338ae2c))
- **docx:** Keep cell paragraph spacing across a text frame's edge ([d4a2529](https://github.com/ChristopherVR/ooxml/commit/d4a2529620beb6d8dc603194fecddeb5fda2d0dd))
- **docx:** Collapse cell paragraph spacing where a text frame ends ([d63e3d3](https://github.com/ChristopherVR/ooxml/commit/d63e3d37398f4aed862972227b85bdfb652720de))
- **docx:** Draw no list number for a paragraph holding only a page break ([a0410df](https://github.com/ChristopherVR/ooxml/commit/a0410df3a369c9be4d1f6055bac8019f14b060a9))
- **docx:** Do not size a row with a continued vertical merge cell ([903424e](https://github.com/ChristopherVR/ooxml/commit/903424e0a084d22581ac70e15b9f30e8f82d7a29))
- **docx:** Keep the continuation notice height under footnotes before mode 15 ([8c2b4d9](https://github.com/ChristopherVR/ooxml/commit/8c2b4d91cd0dbe40f8f979eb0a26c9dc348b0f82))
- **docx:** Lay endnotes out at the end of their section when settings ask ([a6194f3](https://github.com/ChristopherVR/ooxml/commit/a6194f34531fdb6417b4368f64e4beec581cadb2))
- **docx:** Set the endnote separator above the endnotes ([0e32c7c](https://github.com/ChristopherVR/ooxml/commit/0e32c7cb2f83d9f44fd6de82a1aa6ea6dc315a41))
- **docx:** Drop a float-only last section paragraph before its endnotes in legacy modes ([bb07aa5](https://github.com/ChristopherVR/ooxml/commit/bb07aa5ea80b9a0fb37fa94677f0b143292661c6))
- **docx:** Run a continuous band down to the bottom of the page it shares ([497958c](https://github.com/ChristopherVR/ooxml/commit/497958c8cd0ee3246de6f3b4028685246bfd6d24))
- **docx:** Honour w:noLeading in the legacy compatibility modes ([300e7db](https://github.com/ChristopherVR/ooxml/commit/300e7db9d5428df5cf4706dc82710a8752866dd4))
- **docx:** Track paragraph marks of pastes and Enter over a selection ([634dfd5](https://github.com/ChristopherVR/ooxml/commit/634dfd50e9f29835e41338a6bd2bc38a54c0a978))
- **docx:** Track whole paragraphs pasted after the last paragraph ([cbdcbce](https://github.com/ChristopherVR/ooxml/commit/cbdcbceba5c2144bd1799cebc199e33044905f15))
- **docx:** Keep bookmarks when accepting a deleted paragraph mark ([978c924](https://github.com/ChristopherVR/ooxml/commit/978c9241245fee2a1af27035117062f0b771aabf))
- **docx:** Measure a missing font with the face Word draws it with ([c9d5c87](https://github.com/ChristopherVR/ooxml/commit/c9d5c8706244a2fd717d094bd71874e2817ae991))
- **docx:** Place Office fonts' baselines on their Windows descent ([d55d52e](https://github.com/ChristopherVR/ooxml/commit/d55d52e71fc3f6e2b11443e459efed8eef4b19a7))
- **docx:** Take the font table alternate's Windows descent too ([dafdb5d](https://github.com/ChristopherVR/ooxml/commit/dafdb5d9f453bd8a2c572a53ca862618f2b5a7c1))
- **docx:** Keep a font's line when only its alternate is an Office font ([a425b57](https://github.com/ChristopherVR/ooxml/commit/a425b571b867b548c7f9e027cce007bfdbcab6f6))
- **text:** Lay Roboto out on its Windows metrics, as Word does ([73bded3](https://github.com/ChristopherVR/ooxml/commit/73bded3635548bdffe2aa22db08f724cfd4bda8f))
- **docx:** Draw a Latin semicolon font name as one name, like Word ([2f60faf](https://github.com/ChristopherVR/ooxml/commit/2f60faf30d3bca5d3676fd3055c8bc4fd8588d67))
- **docx:** Extend Word's alias table for semicolon font names ([83da16e](https://github.com/ChristopherVR/ooxml/commit/83da16e5d317df66a58086c90003f46b943cd727))
- **docx:** Draw Linux Libertine with Cambria, as Word does ([d3d479f](https://github.com/ChristopherVR/ooxml/commit/d3d479f9cde323925cfcc5bc7749bb0c0badf498))
- **docx:** Follow Word's alias table for plain Futura, Palatino, Times ([25e8b32](https://github.com/ChristopherVR/ooxml/commit/25e8b32f328cdb8621770c21f1f94f377b30d224))
- **docx:** Draw Noto Sans Symbols with the face Word draws it with ([0bf002e](https://github.com/ChristopherVR/ooxml/commit/0bf002eaf7659fe9b9ba1b318e3f5100a0118fdc))
- **docx:** Leave the bookmarks of paragraphs an edit does not touch ([9ae9c98](https://github.com/ChristopherVR/ooxml/commit/9ae9c9801f29ffb78917f7d4930a6d936bfe0690))
- **docx:** Repair field results only where an edit touched them ([d238cac](https://github.com/ChristopherVR/ooxml/commit/d238cacfef7176968767349f122ec89661f381d9))
- **docx:** Read hyphen and symbol runs of a field result as result text ([7213674](https://github.com/ChristopherVR/ooxml/commit/7213674603b516fbc38109387c3cf1172cdd9bee))
- **pdf:** Embed fonts a host passes as WOFF 1.0 ([b2b3182](https://github.com/ChristopherVR/ooxml/commit/b2b31828d2d2eb9075c14401abecf9a535a17d3d))
- **docx:** Draw w:hint="eastAsia" punctuation and symbols in the East Asian font ([a28ea7d](https://github.com/ChristopherVR/ooxml/commit/a28ea7df3469505b036058ea1a3ea32a2893e16a))
- **docx:** Read a theme's localized East Asian font name for a hinted run ([98b9112](https://github.com/ChristopherVR/ooxml/commit/98b91124e2e3e6b6378c8773fd809a10dc4cc19c))
- **docx:** Keep w:hint="eastAsia" through edits, in Word's ranges only ([52a8605](https://github.com/ChristopherVR/ooxml/commit/52a8605dd4bb708d3f37fd310cdd0a80efd57b8a))
- **docx:** Hyphenate French in older compatibility modes too ([5ddea08](https://github.com/ChristopherVR/ooxml/commit/5ddea088ce507880a053c8d65c12c00ce461aa01))
- **docx:** Load the English and French hyphenation patterns separately ([e9cfde3](https://github.com/ChristopherVR/ooxml/commit/e9cfde3320d706d9b60646095f71e404a8b38a21))
- **docx:** Accept the language ids Word writes besides BCP 47 tags ([b2879ce](https://github.com/ChristopherVR/ooxml/commit/b2879ce1c610628dc0c5e8430c484cf1f351f0c8))
- **docx:** Leave a language value that is no language id in the source ([aa1ce85](https://github.com/ChristopherVR/ooxml/commit/aa1ce85ef8d0268275bd3f4649ebf46063942180))
- **docx:** Keep Word language ids apart from the BCP 47 check ([fda10f2](https://github.com/ChristopherVR/ooxml/commit/fda10f29684068eac902cb620e04250ac939911c))
- **docx:** Keep another reviewer's change when resolving a tracked row ([444e607](https://github.com/ChristopherVR/ooxml/commit/444e6077b1439be83c652e86f1a76d15038e1d93))
- **docx:** Read emoji Word saves with a fallback and keep them through edits ([91279da](https://github.com/ChristopherVR/ooxml/commit/91279da92ef9966e8e8b25c08a515b9e4bc4bae5))
- **docx:** Keep forced Track Changes recording in rooms and stories ([c96c573](https://github.com/ChristopherVR/ooxml/commit/c96c5731941d88a709ed252d48b3005958dd9e34))
- **docx:** Keep the hyphenation loaders out of the layout bundle ([10aaa64](https://github.com/ChristopherVR/ooxml/commit/10aaa640202147de1c001f05a57090b3c125ae86))
- **docx:** Keep block content controls in table cells written from the model ([84023fd](https://github.com/ChristopherVR/ooxml/commit/84023fddf6325e0058be92be2d59919825c0484f))
- **ci:** Capture the complete npm package manifest ([3b421a9](https://github.com/ChristopherVR/ooxml/commit/3b421a9dd9c654e21e5cd18cfcce4d0a3d67c99b))
- **xlsx:** Preserve invalid XNPV schedule positions ([d0519e2](https://github.com/ChristopherVR/ooxml/commit/d0519e2fef14237551bd5c84f9862eb719f791ac))
- **visio:** Preserve layer Snap and Glue edits ([3e88ac2](https://github.com/ChristopherVR/ooxml/commit/3e88ac2febdf7b6ecddf805dd44d64c7e21a38c8))
- **teams:** Match equivalent accented message searches ([80bc892](https://github.com/ChristopherVR/ooxml/commit/80bc8921a37af8149c8d2e6be106cc556db35cd0))
- **xlsx:** Validate XIRR array schedules in input order ([03ef935](https://github.com/ChristopherVR/ooxml/commit/03ef93572907c86cfe96a31b8cb818cd69b31e82))
- **ci:** Lint for adjacent overlapping regexp runs and fix them all ([ab3627e](https://github.com/ChristopherVR/ooxml/commit/ab3627edc25c5c92ca2955f608babf7bbbc16f0c))
- **docx:** Deduct only a percentage table's real outer border strokes ([d0d2ec9](https://github.com/ChristopherVR/ooxml/commit/d0d2ec9b792b099234e11daa857b7d0ebdb64a1b))
- **docx:** Keep legacy space after running into the notes separator ([2934445](https://github.com/ChristopherVR/ooxml/commit/2934445276c8c82198d214b5a3b7fde5b5762a40))
- **docx:** Skip malformed host decorations instead of throwing ([9e899ca](https://github.com/ChristopherVR/ooxml/commit/9e899ca249c6ac43fff99f1ab3902499ed211bdc))
- **docx:** Keep empty runs of a complex field without an id ([2ebbbef](https://github.com/ChristopherVR/ooxml/commit/2ebbbef95f2f6ae38db9ac16056d118693a111d8))
- **pptx:** Preserve line breaks in edited chart point labels ([125f2d9](https://github.com/ChristopherVR/ooxml/commit/125f2d9baaa4a8c61bd63d8bd7935655337a0e7a))
- **visio:** Recalculate TYPE on ordinary shapes ([b7a637d](https://github.com/ChristopherVR/ooxml/commit/b7a637d90de33c478e7eade96375084107db2d95))
- **xlsx:** Preserve interior blanks in XIRR ranges ([b9250ea](https://github.com/ChristopherVR/ooxml/commit/b9250eae38d26806b0717a4f3eeb85db8d651f4d))
- **teams:** Match canonically equivalent file names in search ([ce912eb](https://github.com/ChristopherVR/ooxml/commit/ce912eb6d8d807d034cc2e83f08ef1ebea7d8dd0))
- **visio:** Recalculate clock parts from 24-hour text ([7243560](https://github.com/ChristopherVR/ooxml/commit/724356092c9460191c33c89b48408cf86b776abd))
- **xlsx:** Preserve basic XLSB inline list validation ([a5db153](https://github.com/ChristopherVR/ooxml/commit/a5db153338a86c68d4b655242a9e1f12a3c43f54))
- **pptx:** Keep custom show IDs valid and links stable ([2dc4dd0](https://github.com/ChristopherVR/ooxml/commit/2dc4dd04af3f6a43b640d55922b02dc68cfdb046))
- **visio:** Recalculate calendar fields for Gregorian text ([dd5dbd2](https://github.com/ChristopherVR/ooxml/commit/dd5dbd25a7c23813a3053f60b3bd24cdaf45d200))
- **teams:** Preserve mention offsets after Unicode case expansion ([b8f8e32](https://github.com/ChristopherVR/ooxml/commit/b8f8e32b0de1d02318d232b3cfca3134f544c399))
- **xlsx:** Preserve XLSB inline list prompts and alerts ([fef91ac](https://github.com/ChristopherVR/ooxml/commit/fef91acf935bcdc67008090184fc72f99785602b))
- **docx:** Fit spacing after lines clearing legacy floating tables ([a052b54](https://github.com/ChristopherVR/ooxml/commit/a052b54168db10b1893e752d51cb5493601f4f8a))
- **pptx:** Round-trip layout master shape visibility ([fabd299](https://github.com/ChristopherVR/ooxml/commit/fabd299112ebbec540e4e63d1a3bc85dbe7345e5))
- **visio:** Preserve clocks in year-first DATETIME text ([2caaea2](https://github.com/ChristopherVR/ooxml/commit/2caaea217873656236468893bc45a447c69d880c))
- **teams:** Parse Markdown block markers in linear time ([3a33669](https://github.com/ChristopherVR/ooxml/commit/3a33669811179ddc32aaf37fae880a395a084476))
- **xlsx:** Preserve absolute XLSB list validation sources ([40759f0](https://github.com/ChristopherVR/ooxml/commit/40759f0620267244c0d42412719a442ba8ba1c92))
- **docx:** Print the required final paragraph after a table ([f689ee3](https://github.com/ChristopherVR/ooxml/commit/f689ee3762215e5b68ddb85de7c1f6815072376d))
- **visio:** Extract clocks from year-first TIMEVALUE text ([939f94c](https://github.com/ChristopherVR/ooxml/commit/939f94c88f3a646de21e343f121a69f7c2e0d8be))
- **xlsx:** Preserve small ACOT and ACOTH angles ([c678877](https://github.com/ChristopherVR/ooxml/commit/c678877d6fac9b7053a0637a6e1ec24ced166d97))
- **docx:** Keep earlier text when a floating table cannot share the page ([a471085](https://github.com/ChristopherVR/ooxml/commit/a47108537f78c028ff023ace563e25e6fb4e751f))
- **pptx:** Preserve authored whitespace in layout names ([a928d2c](https://github.com/ChristopherVR/ooxml/commit/a928d2ca490869301d9c1e625d80e65a1ee8cfa9))
- **visio:** Read clock components from AM and PM text ([580901a](https://github.com/ChristopherVR/ooxml/commit/580901a8eff3a7dacf81bc670436d4a6d1eeff5e))
- **xlsx:** Preserve explicit tiny COMPLEX coefficients ([5074e22](https://github.com/ChristopherVR/ooxml/commit/5074e22794f1d84d296240f0feace80145755a06))
- **docx:** Preserve wrapped legacy marks between floating tables ([cf25ef9](https://github.com/ChristopherVR/ooxml/commit/cf25ef91b541d901512bca9b0c3869b0e6f90840))
- **xlsx:** Distinguish logicals and blank complex operands ([ed17549](https://github.com/ChristopherVR/ooxml/commit/ed17549ac7a0024d5d4ad8611ba48a9fd0d25f19))
- **docx:** Continue spacing clearance across adjacent legacy floats ([60b8d16](https://github.com/ChristopherVR/ooxml/commit/60b8d165a06fee7c285e03fe5a988e45b2d232c5))
- **xlsx:** Preserve explicit complex suffix agreement ([9423427](https://github.com/ChristopherVR/ooxml/commit/94234274fcebffe8d27e7f8317936270d506d09c))
- **visio:** Extract clock fields from year-first date text ([c12e272](https://github.com/ChristopherVR/ooxml/commit/c12e272b07c6ccc35937cc17cd4ca1c3611ca4bb))
- **visio:** Accept omitted ShapeSheet date locale ([b5a5f33](https://github.com/ChristopherVR/ooxml/commit/b5a5f3363716fc83a071c3eae7783004789a74b5))
- **xlsx:** Match IMPRODUCT for blank cells in sparse ranges ([5670b86](https://github.com/ChristopherVR/ooxml/commit/5670b860811249c53afb7d2192fad8774f1e9d01))

### Performance

- **docx:** Load the Word writer on the first save from the loader ([31c2129](https://github.com/ChristopherVR/ooxml/commit/31c212989f157fd1f9dbe028923a9c85c410ef9d))

### Documentation

- **docx:** Say when compareDocuments reports paragraphFormatting ([6dae69a](https://github.com/ChristopherVR/ooxml/commit/6dae69ad183e780b2344c44af4e383250f6a6c0e))

### Testing

- **docx:** Stage the writer refusal that shows a paragraph inserted whole ([4cbff67](https://github.com/ChristopherVR/ooxml/commit/4cbff679391c74fecd476d68dcc78e8c77c38e26))
- **docx:** Cover opaque run properties of pictures beside typed text ([fbc6e6e](https://github.com/ChristopherVR/ooxml/commit/fbc6e6e8ac95f8418dd077c8f2a3dcb8a16f4f76))
- **docx:** Type the empty header slots of the splice test ([5f641ff](https://github.com/ChristopherVR/ooxml/commit/5f641ff9c0cfe124c1496e786ebda0455e1142f5))

### Styling

- **docx:** Format the spliced save stack ([c7c83a2](https://github.com/ChristopherVR/ooxml/commit/c7c83a2047b8287ce916587567bcc5260782831f))

## [2.16.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.16.0) - 2026-12-10

### Features

- **docx:** Compare isolated header and footer textboxes ([8ed74a0](https://github.com/ChristopherVR/ooxml/commit/8ed74a0d60804ef7a0c1ec1a71037406b96e08d8))
- **docx:** Track single moves across the last paragraph ([dda233f](https://github.com/ChristopherVR/ooxml/commit/dda233f3bdae88a88b8480489e0f48adc7a95964))
- **docx:** Review isolated inherited header and footer links ([c0b337c](https://github.com/ChristopherVR/ooxml/commit/c0b337c537288eb67548b458001b6d7438606546))
- **docx:** Keep note references paired across nearby edits ([d1dc6a2](https://github.com/ChristopherVR/ooxml/commit/d1dc6a2bf764300057ff0e6fe9fa28b357905478))
- **docx:** Preserve paired note anchors in ordinary table cells ([a9a1e80](https://github.com/ChristopherVR/ooxml/commit/a9a1e80cf139b5c3c1b6182a57478bd9efaeb3dc))
- **visio:** Recalculate scalar ShapeSheet UNICHAR ([6053ec4](https://github.com/ChristopherVR/ooxml/commit/6053ec45b8c23ed476fbeaf5ff0eb78d81432c59))
- **teams:** Find shared files by name in workspace search ([e1c773a](https://github.com/ChristopherVR/ooxml/commit/e1c773a492334ef1c3d205aee8b76b5adde560ae))
- **visio:** Recalculate bounded ShapeSheet repeats ([8c955b9](https://github.com/ChristopherVR/ooxml/commit/8c955b9eda31f8b0ab217bb3a3c9be61c2bb38cc))
- **visio:** Recalculate bounded ShapeSheet TIMEVALUE ([60350fe](https://github.com/ChristopherVR/ooxml/commit/60350fe51fe2c90bcd315dab829319a54308c739))
- **visio:** Evaluate bounded ShapeSheet DATETIME serials ([cf5f712](https://github.com/ChristopherVR/ooxml/commit/cf5f712e5ddbe50531377ac0fae49e8f8519c069))
- **automation:** Add word paragraph insert, delete and run split tools ([6b33d4e](https://github.com/ChristopherVR/ooxml/commit/6b33d4e75d7dd1f1b4a917044883440440f8030d))
- **automation:** Add word content control authoring tools ([ddf28c7](https://github.com/ChristopherVR/ooxml/commit/ddf28c7c1321e961b336b49228637b342d3ada10))
- **automation:** Add word custom xml part tools ([e15ceb3](https://github.com/ChristopherVR/ooxml/commit/e15ceb388f4c6e216555e79a213c6f179653bf8d))
- **automation:** Add a word tool to format runs ([8caf6ad](https://github.com/ChristopherVR/ooxml/commit/8caf6ad3a4f828404a0f7b5b64cbc535d4a994f5))
- **automation:** Add word tools to accept tracked changes and turn tracking off ([4553a47](https://github.com/ChristopherVR/ooxml/commit/4553a47063dd6323528b81d40ec216abfb524378))
- **automation:** Add a word tool to save a document as pdf ([60d4e12](https://github.com/ChristopherVR/ooxml/commit/60d4e122510392fc6254b21e61e525a561d906a0))
- **automation:** Reach headers, footers, notes and text boxes in the word run tools ([f887ce9](https://github.com/ChristopherVR/ooxml/commit/f887ce9c0a3e614a5e83fb6fce7cee2231fe8f47))
- **automation:** Accept a word template as input to the file tools ([02330e3](https://github.com/ChristopherVR/ooxml/commit/02330e3065a047cc5e07228a308c56ba1ee4d22c))
- **automation:** Add word tools to find text and list fields ([a81caa9](https://github.com/ChristopherVR/ooxml/commit/a81caa9387d95890d6e0aa8d340877c454354cef))
- **automation:** Add word tools to insert and remove fields ([c3d6eeb](https://github.com/ChristopherVR/ooxml/commit/c3d6eeb258ee000fc9c50896f991130f445fd9b0))
- **docx:** Add Word's per-part options to compareDocuments ([85df113](https://github.com/ChristopherVR/ooxml/commit/85df1137c41284dcd67ac104d1770266a2fdfc0e))
- **automation:** Add a word tool to delete a run of paragraphs ([62f044d](https://github.com/ChristopherVR/ooxml/commit/62f044d5e9b460d1407499bee3eac9480af36d96))
- **automation:** Wrap a word table row in a content control ([9104dd5](https://github.com/ChristopherVR/ooxml/commit/9104dd51bad4cf49e6117f58260524ff76a74471))
- **automation:** Nest content controls in the word wrap tool ([a047372](https://github.com/ChristopherVR/ooxml/commit/a0473722eb49a4531742832cce06e94ea06eb04d))
- **automation:** Wrap a whole word field in an inline content control ([38011d7](https://github.com/ChristopherVR/ooxml/commit/38011d7df9df371158f372566a8e5a00b80558fe))
- **docx:** Record moved text and reformatted moves in compareDocuments ([ba6ec0b](https://github.com/ChristopherVR/ooxml/commit/ba6ec0b0840f74a3850c811d7e55bffae31bf301))
- **docx:** Track grid, floating and cell flag changes in compareDocuments ([52ad1c1](https://github.com/ChristopherVR/ooxml/commit/52ad1c1cb166f2cd0c23871104d75d585db2cfc9))
- **docx:** Keep every original comment in compareDocuments results ([ef58c7d](https://github.com/ChristopherVR/ooxml/commit/ef58c7d3b3bb659f5f4db3d192418694a64169b7))
- **docx:** Carry deleted drawings and changed boxes in compareDocuments ([a3435d2](https://github.com/ChristopherVR/ooxml/commit/a3435d2ae832d625a17c3221cd8f3d13256f01e4))
- **docx:** Pair sections by their breaks in compareDocuments ([6ef3f74](https://github.com/ChristopherVR/ooxml/commit/6ef3f7420bfe35649775371118acd891ac55ff2d))
- **docx:** Compare nested tables in place in compareDocuments ([fe2798a](https://github.com/ChristopherVR/ooxml/commit/fe2798ad17d0d1a338b06608781d188529046756))
- **docx:** Read and track the remaining table properties in compareDocuments ([7475c34](https://github.com/ChristopherVR/ooxml/commit/7475c3495f5045302b0ed345e8e396d41491eafb))
- **docx:** Carry original parts and their relationships in compareDocuments ([4291323](https://github.com/ChristopherVR/ooxml/commit/4291323970051c57e2f7b3e23eed424db68f93af))
- **docx:** Compare headers added or removed in any section ([a103225](https://github.com/ChristopherVR/ooxml/commit/a103225a4b8baf11d245b4a7c7884e916c6b2cfd))
- **docx:** Compare nested tables added, removed or deleted with a row ([03525e4](https://github.com/ChristopherVR/ooxml/commit/03525e47c99a3887a7925ef9e9fd59e96478d34d))
- **docx:** Atomic fields and a field-select event for hosts ([edfffef](https://github.com/ChristopherVR/ooxml/commit/edfffefc57004a652d42b77d45525ed1d2fc21c5))
- **docx:** Reveal a field or a content control ([159c689](https://github.com/ChristopherVR/ooxml/commit/159c6899436be321d1902bd6916bca941daeca92))
- **automation:** Export a word template to pdf ([f781788](https://github.com/ChristopherVR/ooxml/commit/f7817880e8c7e969f051b473c85c53f213ba25a0))

### Bug Fixes

- **docx:** Omit absent pagination callbacks from section retry ([297f372](https://github.com/ChristopherVR/ooxml/commit/297f372c3e3b37eef9ad2d8483c526adacbfa1b8))
- **docx:** Size and rotate automatic 3-D pie charts ([d2c59d4](https://github.com/ChristopherVR/ooxml/commit/d2c59d4efa81132ed208779baf4058666269cfdb))
- **docx:** Keep pictures sharing an oscillating paragraph together ([f2be944](https://github.com/ChristopherVR/ooxml/commit/f2be944b078b1a0031b7282fbc77669451675803))
- **docx:** Keep fixed captions with their oscillating picture anchor ([f4b9917](https://github.com/ChristopherVR/ooxml/commit/f4b99179d455facc9f9db24ca19114310732138e))
- **docx:** Reconcile anchored pictures across ordinary in-flow tables ([e54dbce](https://github.com/ChristopherVR/ooxml/commit/e54dbcee1c1dfe61d2dbb49d093820b8b3c56302))
- **docx:** Keep 3-D pie leaders outside label text ([f59557d](https://github.com/ChristopherVR/ooxml/commit/f59557d86dfb1f539c496995d8e09dbcd483afd2))
- **xlsx:** Preserve filtered-out cells in Shift Left ([7a0bc91](https://github.com/ChristopherVR/ooxml/commit/7a0bc91080c3da4b6d7f5fc2f6c489f4636760b8))
- **pptx:** Switch the active named slide show on partial save ([8cc2c0f](https://github.com/ChristopherVR/ooxml/commit/8cc2c0fa46defdc0162e7b9b2c2618d3209487ae))
- **visio:** Match scalar ShapeSheet rounding precision ([cae97bb](https://github.com/ChristopherVR/ooxml/commit/cae97bbb77ddfa14834e31530a8308075ac79a79))
- **visio:** Match ShapeSheet LEFT and RIGHT character counts ([c1df927](https://github.com/ChristopherVR/ooxml/commit/c1df927400d44cf2234be1972384774a60e2026d))
- **xlsx:** Search negative text occurrences from the right ([392eacc](https://github.com/ChristopherVR/ooxml/commit/392eaccc75a84c11d627048b6f2e0495e258c201))
- **visio:** Match native ShapeSheet MID scalar indexes ([5b52285](https://github.com/ChristopherVR/ooxml/commit/5b52285d23f1d0d7c91b3bbcff2da6537e8200dd))
- **xlsx:** Match Excel TEXTSPLIT precedence and save text spill caches ([8d4f31f](https://github.com/ChristopherVR/ooxml/commit/8d4f31f5c25ad858e04b2ab92c53fa9c59719d1b))
- **visio:** Match ShapeSheet FIND search options ([7963d43](https://github.com/ChristopherVR/ooxml/commit/7963d43805c8141ea4e120dc3f4e64a3a1fd93a6))
- **xlsx:** Match Excel TEXTSPLIT argument coercion ([7cdc782](https://github.com/ChristopherVR/ooxml/commit/7cdc7823de5b9dd49d1508ccf1827174074c56f1))
- **visio:** Match native ShapeSheet REPLACE scalar ranges ([839fdef](https://github.com/ChristopherVR/ooxml/commit/839fdef32420fdfdd726c25773f942ef62e1e6ca))
- **xlsx:** Match Excel TEXTBEFORE and TEXTAFTER arguments ([4759404](https://github.com/ChristopherVR/ooxml/commit/4759404561af34f961d82fb8e0272ab7914ca231))
- **docx:** Keep note anchors after nearby paragraph shifts ([86174e2](https://github.com/ChristopherVR/ooxml/commit/86174e2fb38f20235d5ba8bb80bf09a2c4c46f8d))
- **visio:** Match ShapeSheet SUBSTITUTE occurrence and case ([8d51b24](https://github.com/ChristopherVR/ooxml/commit/8d51b24744307918396e58fffe2705a6f6263f43))
- **docx:** Keep note anchors when paragraph edits balance ([7454541](https://github.com/ChristopherVR/ooxml/commit/74545418bb30b31306f18cd621dd42ecfeaee448))
- **xlsx:** Preserve dotted I delimiter offsets ([48aa328](https://github.com/ChristopherVR/ooxml/commit/48aa3281b65d5dc3b99b21ca8fad06582c6c9123))
- **visio:** Decode Windows-1252 ShapeSheet CHAR values ([b5340ac](https://github.com/ChristopherVR/ooxml/commit/b5340acec9bc8be3770d1556d4bbcd07e7995546))
- **docx:** Preserve multiple shifted notes in one passage ([8a9471b](https://github.com/ChristopherVR/ooxml/commit/8a9471b671d16a6655c4d563c15da5eb600785f3))
- **xlsx:** Match Excel sigma delimiter casing ([52f7f17](https://github.com/ChristopherVR/ooxml/commit/52f7f17daa53ef0835e3ff3def0c71c48deda5f3))
- **docx:** Compare inline links in inherited headers and footers ([0895ae2](https://github.com/ChristopherVR/ooxml/commit/0895ae2a01e48184ff10aebfa6d5dd25ed2333cf))
- **xlsx:** Validate text occurrence against delimiter length ([b39e4b5](https://github.com/ChristopherVR/ooxml/commit/b39e4b586a19f0c33c794f6620cf0eec51c7bdc6))
- **pptx:** Retain single strikethrough in slide exports ([23b4f8d](https://github.com/ChristopherVR/ooxml/commit/23b4f8d950d68003a2b19e36cae3df9e875f432e))
- **visio:** Coerce scalar text in ShapeSheet UNICHAR ([e1afee0](https://github.com/ChristopherVR/ooxml/commit/e1afee09cd9e879047fe50f11c0853d6ec044ed4))
- **docx:** Read a comment reference run that holds a cached page break ([#917](https://github.com/ChristopherVR/ooxml/issues/917)) ([8e0d340](https://github.com/ChristopherVR/ooxml/commit/8e0d340f83228f209a6167cbf47dcaaf900f16b0))
- **docx:** Keep the result of a formula over a nested field ([#930](https://github.com/ChristopherVR/ooxml/issues/930)) ([715595d](https://github.com/ChristopherVR/ooxml/commit/715595db037fce8e8694627a36cfbf16a92fd228))
- **xlsx:** Match empty delimiters after a single code unit ([eca7a28](https://github.com/ChristopherVR/ooxml/commit/eca7a28f490b9ab5ce50f6ab1720e83290f16902))
- **docx:** Compare plain text after retargeted story links ([978b76f](https://github.com/ChristopherVR/ooxml/commit/978b76f8bb99e07e09a30b5ea683c78a8d93fcf0))
- **visio:** Match ShapeSheet TRIM whitespace ([d53015d](https://github.com/ChristopherVR/ooxml/commit/d53015ddb94eb3c9122152f7f0a96dc1a4d9a560))
- **xlsx:** Preserve distinct delimiter characters ([f27d648](https://github.com/ChristopherVR/ooxml/commit/f27d6485917ece6d1b940a9e1325f9e4f481e4fe))
- **xlsx:** Preserve measured case distinctions in text delimiters ([17e7941](https://github.com/ChristopherVR/ooxml/commit/17e7941dd1dca7387560e736114807e2c4832d9b))
- **xlsx:** Match Excel Unicode surrogate errors ([8b959e3](https://github.com/ChristopherVR/ooxml/commit/8b959e3b4dfd4956690e16841e9f940451bafcd4))
- **xlsx:** Reject out-of-range bit shift counts ([8c574e9](https://github.com/ChristopherVR/ooxml/commit/8c574e9b81c0eccf177f2fda14cbb63cbbfdf1ec))
- **docx:** Restore tracked printer tray settings on rejection ([a759fc5](https://github.com/ChristopherVR/ooxml/commit/a759fc523b9314e85f2569759060cb9747fce3f8))
- **xlsx:** Enforce the Excel ARABIC length limit ([7cc59db](https://github.com/ChristopherVR/ooxml/commit/7cc59db22600233fad7a72b889d6f5d574ff1824))
- **xlsx:** Enforce the workbook date base for week formulas ([ef53af6](https://github.com/ChristopherVR/ooxml/commit/ef53af69c2d77e12e9c613957c23e5d753a7cf5d))
- **docx:** Restore the default section break when rejecting ([8156a47](https://github.com/ChristopherVR/ooxml/commit/8156a4796e2fceacee9fe914ddb9381b18284050))
- **docx:** Size an AutoFit column that only exists in merged cells ([a44c487](https://github.com/ChristopherVR/ooxml/commit/a44c4877e19c4244d804171549f51a8791813dbd))
- **docx:** Keep bookmark edges at one place in the order Word wrote them ([9e15847](https://github.com/ChristopherVR/ooxml/commit/9e1584739099a3d4272b816a5111214688b98c9a))
- **docx:** Size a legacy check box from its field code formatting ([dd939e7](https://github.com/ChristopherVR/ooxml/commit/dd939e740c7fccf8567987ca9e17ff3cdf46184e))
- **docx:** Compare a cell's contextual space before with the paragraph before it ([07d0c14](https://github.com/ChristopherVR/ooxml/commit/07d0c140578dabfa1df8895bc18a05b2f24f5f08))
- **docx:** Consume a bordered paragraph's leading page break like Word ([04b3270](https://github.com/ChristopherVR/ooxml/commit/04b3270da09d2c0c65f8b928f1704a10f6c68832))
- **docx:** Start text under a column-wide picture at its paragraph's top ([da842e1](https://github.com/ChristopherVR/ooxml/commit/da842e16a599776305c31c99feea412c3dfbea28))
- **docx:** Keep a run that was inserted and then deleted ([8b6b54f](https://github.com/ChristopherVR/ooxml/commit/8b6b54fa39b240f1dbdbd28e6a527e8f314fca57))
- **docx:** Keep a removed author's name in the document's language ([474014d](https://github.com/ChristopherVR/ooxml/commit/474014dd6d6bdb66019fd7ebdf77ce9bec986dac))
- **docx:** Scale a fixed table's grid to its percentage width ([73cc6b6](https://github.com/ChristopherVR/ooxml/commit/73cc6b68c5db3270344b645f7f5736a5e4e835f1))
- **docx:** Honour a style's clear of its numbering level's tab stop ([7feb6d2](https://github.com/ChristopherVR/ooxml/commit/7feb6d27d00843d889b1240d698eb71a5a220db3))
- **docx:** Keep markup between blocks with its block when blocks come and go ([197907e](https://github.com/ChristopherVR/ooxml/commit/197907e568788602ac310e658de9dd8a13a647a9))
- **docx:** Keep nested inline content controls when text around them is edited ([62aafed](https://github.com/ChristopherVR/ooxml/commit/62aafedb1227d3ab5f787a5cf9e8c969d0c25c25))
- **docx:** Break an overlong word after the tabs that start its line ([8cb6131](https://github.com/ChristopherVR/ooxml/commit/8cb61310e88df0a6aa4c069249b3fbfff17992e2))
- **docx:** Start a splitting page-anchored table at its position ([0996760](https://github.com/ChristopherVR/ooxml/commit/0996760f18491c1e00fae2de8a3d567bc3da4e5e))
- **docx:** Keep a picture bullet's level font out of the line height ([d4802a0](https://github.com/ChristopherVR/ooxml/commit/d4802a0fc140ff4c7b6e12d1f1864d829beb9236))
- **docx:** Keep a right tab stop that lies in the right indent ([0a72a6c](https://github.com/ChristopherVR/ooxml/commit/0a72a6cb5591f82baabd2def147e241bb928f5cb))
- **docx:** Keep a row's minimum height below its top rule outside the frame model ([e516dd6](https://github.com/ChristopherVR/ooxml/commit/e516dd6b91cecfde8ef8b78ec01bf0f93c1cecf9))
- **docx:** Print a right-to-left section's line numbers on the right ([ad6d50e](https://github.com/ChristopherVR/ooxml/commit/ad6d50ed58111204e5154ff9fd1d47bacc077ad1))
- **docx:** Number every level of a single-level list with level 0 ([08ba4b7](https://github.com/ChristopherVR/ooxml/commit/08ba4b7ccf5bf379bfa68084b62238647ee0180b))
- **docx:** Splice the body of a document with a page colour ([846766c](https://github.com/ChristopherVR/ooxml/commit/846766c11d34c1f18e289db221a557d31ac9ad3a))
- **docx:** Splice an edit beside a block content control ([4e179f3](https://github.com/ChristopherVR/ooxml/commit/4e179f3cf6166a0997bef26d3811ee16bd84d81c))
- **docx:** Edit a paragraph whose page break shares a run with text ([bc3ac7c](https://github.com/ChristopherVR/ooxml/commit/bc3ac7c0d6e4adf824c64a8e2b2a188adb694eb5))
- **docx:** Give each part of a run split at a marker its own xml:space ([42df138](https://github.com/ChristopherVR/ooxml/commit/42df1383a23582fae865eee9dbd93cb815adf9d1))
- **docx:** Keep unplaced bookmark markers when other text is edited ([55a8f2b](https://github.com/ChristopherVR/ooxml/commit/55a8f2bcc449fe16f708ba19ac628d883f435dcd))
- **docx:** Keep the body untouched when only a header or footer text changes ([3e12e01](https://github.com/ChristopherVR/ooxml/commit/3e12e010db8f281441767b472df1894e1e0aac39))
- **docx:** Draw a header or footer table placed against the page ([7e2a7ac](https://github.com/ChristopherVR/ooxml/commit/7e2a7ac4e5b280f2770d75c96a39cca64d85c863))
- **docx:** Keep the ideographic space that ends a STYLEREF number ([ec605dc](https://github.com/ChristopherVR/ooxml/commit/ec605dc0422c7069c63ce21c881f57e7de220dca))
- **docx:** Move a tab down with a word split across runs that does not fit ([dd52260](https://github.com/ChristopherVR/ooxml/commit/dd52260659a375701b964d74da40eb4e1b2d26bd))
- **docx:** Move an in-flow table below an overlapping wrapped picture ([f021430](https://github.com/ChristopherVR/ooxml/commit/f021430b96c048e19fa8f0cd522a8ff200cb65f9))
- **docx:** Keep a text-anchored floating table's offset when it flows ([b4cca6a](https://github.com/ChristopherVR/ooxml/commit/b4cca6a7ccc238111c6fb85c4806d26c8bd257d3))
- **docx:** Track inserted and deleted breaks and note references ([c37481c](https://github.com/ChristopherVR/ooxml/commit/c37481c85f51936d733cc210ff8ce657b9afc5fd))
- **docx:** Keep a reviewer's deletion when another deletion covers it ([411717d](https://github.com/ChristopherVR/ooxml/commit/411717da1d7bd95da8926d2529e52ef29cf31655))
- **docx:** Align unframed cells to the row's top edge and let bottom rules overhang ([dd4c7fc](https://github.com/ChristopherVR/ooxml/commit/dd4c7fcdb36b0a8d7f2e0892f15c1cac613243b5))
- **docx:** Keep a hyperlink whose relationship is missing through edits ([346bf40](https://github.com/ChristopherVR/ooxml/commit/346bf408a6089905781c170064c8159bf93f9660))
- **docx:** Read a wrap distance stored as unsigned -1 as no clear space ([b679a68](https://github.com/ChristopherVR/ooxml/commit/b679a680cb784b19c0dee9aa37e56a74cc0d18ee))
- **docx:** Compare contextual spacing with the paragraphs at a table's edges ([3c52c15](https://github.com/ChristopherVR/ooxml/commit/3c52c1577ab8d222621781477a90643351c09f81))
- **docx:** Drop the unreachable before-table branch ([#976](https://github.com/ChristopherVR/ooxml/issues/976)) ([494359b](https://github.com/ChristopherVR/ooxml/commit/494359bea209c98b62421e345b2b35e2b41ecbc9))
- **docx:** Draw characters an embedded subset lacks in Times New Roman ([f6e4687](https://github.com/ChristopherVR/ooxml/commit/f6e46879ee5def712ff5979f5a22e89aadf81a4e))
- **docx:** Put a page-positioned floating table on its anchor's page ([f3e941f](https://github.com/ChristopherVR/ooxml/commit/f3e941f2b2b00ca13aba6542bf8c1cd586ca36b2))
- **docx:** End a footnote line at a page or column break ([8bb73f9](https://github.com/ChristopherVR/ooxml/commit/8bb73f983d325f7ebe773bd796b093fae16ed716))
- **docx:** Space a line a Symbol bullet raises from its text's line ([ba5cf2e](https://github.com/ChristopherVR/ooxml/commit/ba5cf2e93bbb2b6138ed33e9d0056e09bfe72b62))
- **docx:** Join equal runs after resolving revisions in a part ([d5b3bf2](https://github.com/ChristopherVR/ooxml/commit/d5b3bf2be927c2ee98494a0530061ef7bdfe76c7))
- **docx:** Apply table widow control cell by cell when cells keep content ([6a2650b](https://github.com/ChristopherVR/ooxml/commit/6a2650ba102f5ffe8e733ce7dc947b04f5dab7cf))
- **docx:** Keep fields whole in headers, footers and notes ([be641fd](https://github.com/ChristopherVR/ooxml/commit/be641fdb977018e68cc4f63bc8fbc1f2fe332e4a))
- **docx:** Start a vertical merge at a continue cell with nothing merged above ([efbf651](https://github.com/ChristopherVR/ooxml/commit/efbf651e756aaf88524b9549fce5599e1213716c))
- **docx:** Split a floating table at the page end whatever its keeps ([ebbd4fd](https://github.com/ChristopherVR/ooxml/commit/ebbd4fd8cc341e5f97acde1a7758868ef537385a))
- **docx:** Scale w14:shadow line room with the run size ([7400cdd](https://github.com/ChristopherVR/ooxml/commit/7400cdd3018ec247a9a8643e5dade35f050761ed))
- **docx:** Keep legacy table rows whole in a keep-with-next chain ([83a076d](https://github.com/ChristopherVR/ooxml/commit/83a076d67efaac229ba8cfaf22c9258e17ccf0b1))
- **docx:** Group identical paragraph borders inside table cells ([4b82e28](https://github.com/ChristopherVR/ooxml/commit/4b82e2800ab9d3cf50c1f7f373df301c345ef3f9))
- **docx:** Keep paragraphs that only lost empty runs in the editor as they were ([6da308b](https://github.com/ChristopherVR/ooxml/commit/6da308bf2add518065bf7c7eaa702465a4646a79))
- **docx:** Keep a paragraph whose run came back split as it was ([dc9a6f5](https://github.com/ChristopherVR/ooxml/commit/dc9a6f53e9e125a30bf835adcae55fce5d0fede0))
- **docx:** Edit a paragraph whose page break shares a run with text ([1e23b3f](https://github.com/ChristopherVR/ooxml/commit/1e23b3fefcf707d9cd1e1cd81e32300ab7ea46a8))
- **docx:** Keep line and page breaks that clear floating objects through edits ([187a96b](https://github.com/ChristopherVR/ooxml/commit/187a96b68c2624ecc18299a0c81e8f57f455a99f))
- **docx:** Keep nested inline content controls when text around them is edited ([90c1d5f](https://github.com/ChristopherVR/ooxml/commit/90c1d5fc00b3a0bab393cafd30802cc0491df738))
- **docx:** Edit text inside a nested content control or a hyperlink held in one ([179e6f8](https://github.com/ChristopherVR/ooxml/commit/179e6f8c4961016eca5a1b625f5f5b5723d95931))
- **docx:** Keep nested inline content controls when text around them is edited ([2e780fe](https://github.com/ChristopherVR/ooxml/commit/2e780fe87e92278147626122ada1ca8816d0c2a9))
- **docx:** Edit text inside a nested content control or a hyperlink held in one ([2cb848e](https://github.com/ChristopherVR/ooxml/commit/2cb848ecea8e88a2fcaec5e10167a95e21f37c03))
- **docx:** Save nested content controls after the editor drops empty runs ([d0c8930](https://github.com/ChristopherVR/ooxml/commit/d0c8930a2f54a41e4263c2945520f4a1fc8e5535))
- **docx:** Keep nested inline content controls when text around them is edited ([8435f3e](https://github.com/ChristopherVR/ooxml/commit/8435f3ef66d633d3a9d82db28298c93db53a44ce))
- **docx:** Edit text inside a nested content control or a hyperlink held in one ([07858ce](https://github.com/ChristopherVR/ooxml/commit/07858ce08b0738b4796cbdb1403a513570fc931e))
- **docx:** Read hyperlinks nested in hyperlinks and keep them through edits ([14f4484](https://github.com/ChristopherVR/ooxml/commit/14f4484dbbf26a3c9ed532cd03ef0de860dbd576))
- **docx:** Keep the text's descent under a list label ([650f653](https://github.com/ChristopherVR/ooxml/commit/650f6535f41fd2ea19e9b08b418192dc4c383eaf))
- **docx:** Read a negative list level as level 0 ([c679a8a](https://github.com/ChristopherVR/ooxml/commit/c679a8a7dc720017e38af7ada1f961ba10d4b707))
- **docx:** Match a drawing without media to its own source run ([0837b63](https://github.com/ChristopherVR/ooxml/commit/0837b631c073c0234243b69a92b1bb889b3caa85))
- **docx:** Save an edit beside a field that holds private data ([47e56b0](https://github.com/ChristopherVR/ooxml/commit/47e56b041bc36ec7b1d518a6ab78cbb42e2d12b5))
- **docx:** Keep an empty source run empty when its paragraph is written ([7e68257](https://github.com/ChristopherVR/ooxml/commit/7e68257e0f559d9530d3c7c36135762aed0cb06a))
- **docx:** Add no section properties to a body that has none ([db23db7](https://github.com/ChristopherVR/ooxml/commit/db23db759fb9a9b8439c351828a2451fb5d45894))
- **docx:** Compare a cell's contextual space before with the paragraph before it ([b3031ec](https://github.com/ChristopherVR/ooxml/commit/b3031ec26e6df2b35e0c22309d339b4bd2262260))
- **docx:** Compare contextual spacing after a nested table with its last cell ([d5c4887](https://github.com/ChristopherVR/ooxml/commit/d5c4887cbca5d917bee746f85ac6518c69cbe24e))
- **docx:** Move a tab down with a word split across runs that does not fit ([5aa9582](https://github.com/ChristopherVR/ooxml/commit/5aa9582ca10bac70886c1637c6c87cd3b8127a3d))
- **docx:** Break header and footer lines at the edges of page number fields ([246cd96](https://github.com/ChristopherVR/ooxml/commit/246cd969d3e9e021f5218a8e2522f425484f0fac))
- **docx:** Keep a removed author's name in the document's language ([bc4b04b](https://github.com/ChristopherVR/ooxml/commit/bc4b04bca4c680d726f986d4125a3e995595a6ea))
- **docx:** Keep the name a Chinese Word gives a removed author ([d20901d](https://github.com/ChristopherVR/ooxml/commit/d20901d760de72a5530ad079b1cebc482f6f83c3))
- **docx:** Give legacy East Asian fonts Word's line in the browser ([931f3b7](https://github.com/ChristopherVR/ooxml/commit/931f3b7dcd1d8dc7f64367bdda6426410dde4831))
- **docx:** Keep the bytes of untouched notes and header paragraphs ([0b29cac](https://github.com/ChristopherVR/ooxml/commit/0b29cac8989a48f8c317a6ace4f4b1f12fc2d266))
- **docx:** Walk deeper when keeping a part's untouched markup ([4976bd4](https://github.com/ChristopherVR/ooxml/commit/4976bd41bd44fab4ccbeca1085cacc083060dc45))
- **docx:** Keep the bytes of untouched notes and header paragraphs ([37e8a53](https://github.com/ChristopherVR/ooxml/commit/37e8a53383827bc7e3bd42670f4475b4a5bccb36))
- **docx:** Preserve space only around XML white space ([bb3f450](https://github.com/ChristopherVR/ooxml/commit/bb3f4501f4a3036a77e56f63e4730c6d13a4223f))
- **docx:** Give a line emptied by a line break the height of the break ([ad8c847](https://github.com/ChristopherVR/ooxml/commit/ad8c847eadca4ba3ba09b108d1a0c92394a4eae8))
- **docx:** Write new block controls inside or around existing ones ([492db77](https://github.com/ChristopherVR/ooxml/commit/492db7742cd8e14634f3b7a445e35f2422953a6c))
- **docx:** Place new paragraphs in the block controls added around kept ones ([efd777d](https://github.com/ChristopherVR/ooxml/commit/efd777d83406fbbe961c870c894c9a188c662722))
- **docx:** Write every level of nested inline content controls ([7e55a63](https://github.com/ChristopherVR/ooxml/commit/7e55a6370031f723f7c9979636154d2804e22ccf))
- **docx:** Write fields and hyperlinks inside inline content controls ([8a5d4df](https://github.com/ChristopherVR/ooxml/commit/8a5d4df5ee148f035d1f19a12e79b729d076e184))
- **automation:** Reuse the control chain helper and drop the nesting claim ([#1002](https://github.com/ChristopherVR/ooxml/issues/1002)) ([c6c656b](https://github.com/ChristopherVR/ooxml/commit/c6c656b6ab0ec361ce45bf7b0db1bfef7fce9d41))
- **deps:** Keep prosemirror-view on 1.43 for the word editor ([#1009](https://github.com/ChristopherVR/ooxml/issues/1009)) ([2975d9f](https://github.com/ChristopherVR/ooxml/commit/2975d9f5b5df3bc70faab6df769c39c77e782050))
- **xlsx:** Avoid padding a vector that fits in one row or column ([49420b6](https://github.com/ChristopherVR/ooxml/commit/49420b6cb56057c7d1309fc1fdc7c3a36c73ba2e))
- **docx:** Restore an unset document grid when rejecting Compare ([eb62b86](https://github.com/ChristopherVR/ooxml/commit/eb62b868a5f3c265474fd93668bca4f62c09ff4e))
- **visio:** Preserve independent legacy font lookups when editing ([e081317](https://github.com/ChristopherVR/ooxml/commit/e081317bee18de7329d303fa69c3ca6e7442cca2))
- **docx:** Move picture wraps from the previous pass with their anchor ([2eb196c](https://github.com/ChristopherVR/ooxml/commit/2eb196c8ede1510f090535cbff54d39b89e80e64))
- **docx:** Lay a column section's break mark under a floating table ([f758c54](https://github.com/ChristopherVR/ooxml/commit/f758c54668524a77183ee764ca80ed6d773d784e))
- **docx:** Scale w14:shadow line room with the run size ([97a598e](https://github.com/ChristopherVR/ooxml/commit/97a598e3fc7379939a3f7e26b955e2f6af748d43))
- **docx:** Add the room of a w14:glow to the line height ([45c6113](https://github.com/ChristopherVR/ooxml/commit/45c61138c52f6e82ffca15a566496f689ae815bf))
- **docx:** Scale w14:shadow line room with the run size ([331156d](https://github.com/ChristopherVR/ooxml/commit/331156d0234b46e394388a5bfe3edd217cc30e9b))
- **docx:** Add the room of a w14:glow to the line height ([77efc86](https://github.com/ChristopherVR/ooxml/commit/77efc868f60eaad8995829b963e580af6c312a41))
- **docx:** Add the room of a w14:reflection below the line ([6b9e3d1](https://github.com/ChristopherVR/ooxml/commit/6b9e3d1805dfb9fa181fd24e4c6a37a2d825a420))
- **docx:** Edit a paragraph whose page break shares a run with text ([d8e1ed8](https://github.com/ChristopherVR/ooxml/commit/d8e1ed8ccdc662069db77f7e4fd996596a7f8603))
- **docx:** Read each drawing of a run that holds several ([f74871e](https://github.com/ChristopherVR/ooxml/commit/f74871ec8f22bcae6e22464c36e63f0eeba42688))
- **docx:** Edit a paragraph whose page break shares a run with text ([3a86455](https://github.com/ChristopherVR/ooxml/commit/3a864559753b068f84fbe47804e423741d5edda2))
- **docx:** Read each drawing of a run that holds several ([a4ed1a5](https://github.com/ChristopherVR/ooxml/commit/a4ed1a5fe35ac4fa9dc97a8221f2aa7825d0e841))
- **docx:** Read each field character of a run that holds several ([7f11e30](https://github.com/ChristopherVR/ooxml/commit/7f11e30e4910858da9d7ddd5b39b2e57481db869))
- **docx:** Edit a paragraph whose page break shares a run with text ([7bb6741](https://github.com/ChristopherVR/ooxml/commit/7bb67418faaadf710db8fb65b15f945c95b1d1d8))
- **docx:** Read each drawing of a run that holds several ([e18eda1](https://github.com/ChristopherVR/ooxml/commit/e18eda159381128466cb9e900e880bd38434171e))
- **docx:** Read each field character of a run that holds several ([f61c389](https://github.com/ChristopherVR/ooxml/commit/f61c389d3d927150a2deded28a1a51fefe1f2c94))
- **docx:** Read a field written in one run as its field ([9110c87](https://github.com/ChristopherVR/ooxml/commit/9110c8705b548270f28ad7ecdefbcca192c83b1e))
- **docx:** Edit a paragraph whose page break shares a run with text ([1899b19](https://github.com/ChristopherVR/ooxml/commit/1899b19ced172591ba593da722fe45573cf521da))
- **docx:** Read each drawing of a run that holds several ([3c05bc8](https://github.com/ChristopherVR/ooxml/commit/3c05bc8d8cba7af01a3ef9f747c4886e1e809807))
- **docx:** Read each field character of a run that holds several ([598b473](https://github.com/ChristopherVR/ooxml/commit/598b4730759074240ae604aac3516069dd05d19d))
- **docx:** Read a field written in one run as its field ([2d4f422](https://github.com/ChristopherVR/ooxml/commit/2d4f422ad34d94c09650d8c7b7961f0c93de7075))
- **docx:** Save a paragraph whose run holds different symbols ([570e203](https://github.com/ChristopherVR/ooxml/commit/570e203de010e1c51cc88914b5041170c4f4984e))
- **docx:** Edit a paragraph whose page break shares a run with text ([758f57a](https://github.com/ChristopherVR/ooxml/commit/758f57ab841d8c717e8561d4e4dda4882c2b603d))
- **docx:** Read each drawing of a run that holds several ([014eae4](https://github.com/ChristopherVR/ooxml/commit/014eae4dab3fcc1b52eeeac5b8c4dab90c37224d))
- **docx:** Read each field character of a run that holds several ([1503620](https://github.com/ChristopherVR/ooxml/commit/1503620cc79622fb37be74b43c1afb5aef088fa3))
- **docx:** Read a field written in one run as its field ([0b13c59](https://github.com/ChristopherVR/ooxml/commit/0b13c591915534dd3933e8aeabcb1810a6a07107))
- **docx:** Save a paragraph whose run holds different symbols ([fd6c228](https://github.com/ChristopherVR/ooxml/commit/fd6c22872953c17851d4f44d3504abf8b48bebc9))
- **docx:** Keep the text that shares a run with a picture ([24433ab](https://github.com/ChristopherVR/ooxml/commit/24433ab849cf235fc0ce35826e68f01867ef2c30))
- **docx:** Edit a paragraph whose page break shares a run with text ([7a1d4a4](https://github.com/ChristopherVR/ooxml/commit/7a1d4a496fce763d72062e8a1a0faca4243fdd5e))
- **docx:** Read each drawing of a run that holds several ([af4b3ec](https://github.com/ChristopherVR/ooxml/commit/af4b3ec9513aace0809f304a97f83533a149fb09))
- **docx:** Read each field character of a run that holds several ([b6880d1](https://github.com/ChristopherVR/ooxml/commit/b6880d12865c64fb009bd52086d1edeba61b3d7c))
- **docx:** Read a field written in one run as its field ([bd5ce8c](https://github.com/ChristopherVR/ooxml/commit/bd5ce8cb574ed680ea81ee57ce2b6340d7e67ee5))
- **docx:** Save a paragraph whose run holds different symbols ([a381e75](https://github.com/ChristopherVR/ooxml/commit/a381e756be2a0302d4f6618f72535d719586b1db))
- **docx:** Keep the text that shares a run with a picture ([a138bc0](https://github.com/ChristopherVR/ooxml/commit/a138bc045efd5a7f891ef9751dddc4e0bfbab8fc))
- **docx:** Float an embedded object whose VML shape is absolutely positioned ([08fbe28](https://github.com/ChristopherVR/ooxml/commit/08fbe28ee58e44521b7e7996eb09009662370bf5))
- **docx:** Measure header and footer heights with each page's PAGE and NUMPAGES ([d29fde8](https://github.com/ChristopherVR/ooxml/commit/d29fde8bff9f142d2d6e6b947f29d2039cea6a51))
- **docx:** Measure a right-to-left paragraph's tab stops from the right margin ([f5cf297](https://github.com/ChristopherVR/ooxml/commit/f5cf29777d1515f43f8fa7c3f6097d777f4fc9dc))
- **docx:** Keep a section mark before a paper size change on the table's page ([2ae9807](https://github.com/ChristopherVR/ooxml/commit/2ae980753be87fda3e88e3b10bc28c730e0aec74))
- **docx:** Collapse a new section's space before with its empty mark ([bcb621e](https://github.com/ChristopherVR/ooxml/commit/bcb621e2f8a32f8453d9eb27170a7467f5e66a17))
- **docx:** Fit the last body paragraph's space after above the notes ([fb1167c](https://github.com/ChristopherVR/ooxml/commit/fb1167c16d203346b1c59772f6fc00860ead026c))
- **docx:** Keep a line that ends a fraction of a twip past the body ([0324c76](https://github.com/ChristopherVR/ooxml/commit/0324c7647de05d952ff0a1e8f8b47db063e1b579))
- **docx:** Move an in-flow table below an overlapping wrapped picture ([bd3d2c2](https://github.com/ChristopherVR/ooxml/commit/bd3d2c26c60f56c823a98e881686a0accc120fc9))
- **docx:** Start a continued table below the page's wrapped pictures ([954123f](https://github.com/ChristopherVR/ooxml/commit/954123f7de702523cd868a7e33a8951792476283))
- **docx:** Move an in-flow table below an overlapping wrapped picture ([cc2076b](https://github.com/ChristopherVR/ooxml/commit/cc2076b746c52ce7785f8193304ceb7c23859072))
- **docx:** Start a continued table below the page's wrapped pictures ([4802bc4](https://github.com/ChristopherVR/ooxml/commit/4802bc4752f8198789b0fdbf1fd2522929e3024e))
- **docx:** Split a floating table at the page end whatever its keeps ([624e685](https://github.com/ChristopherVR/ooxml/commit/624e685b522710979a943d460aca8bde1a804c42))
- **docx:** Keep a text-anchored floating table's offset when it flows ([94e6b3d](https://github.com/ChristopherVR/ooxml/commit/94e6b3d4344c170f725df17be0b2bfd57a516119))
- **docx:** Resolve a page-positioned floating table over the table before it ([9170f3a](https://github.com/ChristopherVR/ooxml/commit/9170f3a101b4586ac805a1d9ddccf1c7ab5342c6))
- **docx:** Track inserted and deleted breaks and note references ([9dc821b](https://github.com/ChristopherVR/ooxml/commit/9dc821bd38d2f3a4eb0becb5d869b64a48b07cef))
- **docx:** Track inserted, deleted and dragged inline pictures ([c8dd20a](https://github.com/ChristopherVR/ooxml/commit/c8dd20a45931bf78d60df4e5d08fa5941b2ec5cb))
- **docx:** Declare SectionFlow's blockIndexes once ([#1037](https://github.com/ChristopherVR/ooxml/issues/1037)) ([049f003](https://github.com/ChristopherVR/ooxml/commit/049f0037dbd3ab76f75a6cc04ed8afacbbef87a7))
- **xlsx:** Keep flattened blank cells numeric in nested formulas ([0baeeba](https://github.com/ChristopherVR/ooxml/commit/0baeeba5d1bc16fa52139f1f35c339dc6a876ed2))
- **visio:** Evaluate DAYOFYEAR on Gregorian date text ([fdfdf2b](https://github.com/ChristopherVR/ooxml/commit/fdfdf2b7663631b6496f5171f0a7314345fdaef9))
- **automation:** Bound a regular expression find in time ([#1072](https://github.com/ChristopherVR/ooxml/issues/1072)) ([83f87a7](https://github.com/ChristopherVR/ooxml/commit/83f87a781620884a057f68494ac587f668f5e731))
- **automation:** Refuse outside fields in any word spelling ([#1001](https://github.com/ChristopherVR/ooxml/issues/1001)) ([60afa05](https://github.com/ChristopherVR/ooxml/commit/60afa053be5ecf2c4e23d3235a161c22e14ff2a5))
- **visio:** Read explicit RGB channel formulas ([50c0523](https://github.com/ChristopherVR/ooxml/commit/50c0523d81eb5ec8ddaf0cab58d08c5ab80f661d))
- **chart:** Fit 3-d pies to word's plot, wall and label placement ([1f042e2](https://github.com/ChristopherVR/ooxml/commit/1f042e23b0186f006aba0a475c768579363ce4be))
- **docx:** Pin moving pictures when the float passes stop unsettled ([11685f5](https://github.com/ChristopherVR/ooxml/commit/11685f5e1eba8c58bf8dd7c2edb415e7715d3d08))
- **visio:** Preserve locale separator formulas during unrelated edits ([fbacd98](https://github.com/ChristopherVR/ooxml/commit/fbacd9884fbabe14ac2cdc1d7693aa9e4212983a))
- **automation:** Refuse new controls inside content-locked controls ([#1081](https://github.com/ChristopherVR/ooxml/issues/1081)) ([73d2cf3](https://github.com/ChristopherVR/ooxml/commit/73d2cf3ad4ff89d0b57b71e06b1b4f92781044a6))
- **docx:** Compare note references without a note as empty notes ([928c122](https://github.com/ChristopherVR/ooxml/commit/928c122a836e4a393f95bb390bb0c82e5f3187de))
- **docx:** Record cross-paragraph moves only where Word does ([804fc27](https://github.com/ChristopherVR/ooxml/commit/804fc2784a614143ff91a4c741faa5c007650a44))
- **docx:** Track hyperlink changes in compareDocuments as Word does ([1243e37](https://github.com/ChristopherVR/ooxml/commit/1243e37696f7fb4f7ea9e3be1ad2682e1afde321))
- **pptx:** Close code scanning file-system race and escape alerts ([0367cfa](https://github.com/ChristopherVR/ooxml/commit/0367cfa0b19a7b1fda3c3482ddcae350c959799f))
- **docx:** Delete comments whose whole range a resolved change removes ([8979558](https://github.com/ChristopherVR/ooxml/commit/897955886c49bbef876137af596aa47f55f6c7f9))
- **docx:** Draw no list label for a paragraph joined to a hidden mark ([0fecf8c](https://github.com/ChristopherVR/ooxml/commit/0fecf8c82a096e89666f13e1e750ddbfa6ef09f0))
- **pptx:** Draw on-slide 3-d pies with the shared pie geometry ([384df8c](https://github.com/ChristopherVR/ooxml/commit/384df8c0441ef982154b36038dcb7b4e1670b201))
- **docx:** Carry a comment mark left in body text instead of refusing the edit ([e04aa40](https://github.com/ChristopherVR/ooxml/commit/e04aa40e29189420fab81246de3d998488e27a26))
- **docx:** Never hang a Latin mark past the margin ([5e92308](https://github.com/ChristopherVR/ooxml/commit/5e9230819465e1f6c9fbd82e952913ccc430daea))

### Reverts

- **docx:** Take out #986's story field guards ([599f3d1](https://github.com/ChristopherVR/ooxml/commit/599f3d173971941e66af1f7a1c2e2bd455b98b8b))
- **docx:** Take out #995, #996 and #997 before #1020 ([766835e](https://github.com/ChristopherVR/ooxml/commit/766835e03b422466cfe43fc3cf9540445ec1d73e))
- **docx:** Take out #993 before #1008's run split tool ([678b679](https://github.com/ChristopherVR/ooxml/commit/678b679bef83cebc8831984d775849465b423510))

### Performance

- **docx:** Load Compare on first use ([b7473f5](https://github.com/ChristopherVR/ooxml/commit/b7473f5e8b9cfd3bebe12bbe0c397358c47a7bd4))

### Testing

- **teams:** Type the attachment-only chat fixture ([82e6382](https://github.com/ChristopherVR/ooxml/commit/82e638258d6696c2d4d99224a77c27ba1fc36587))
- Compare relationship types and hosts exactly in assertions ([567a7c4](https://github.com/ChristopherVR/ooxml/commit/567a7c46d8e5450b2492967b1ed5d608f3c41e0b))
- **pptx:** Verify revision information survives presentation edits ([bb114a1](https://github.com/ChristopherVR/ooxml/commit/bb114a1e862c5a05b4389b86d5b8431640ec98d0))
- **docx:** Expect a break run beside text to split when edited ([#952](https://github.com/ChristopherVR/ooxml/issues/952)) ([2baa404](https://github.com/ChristopherVR/ooxml/commit/2baa4046751cb9ce96fe490807c2564c517c0a3e))
- **docx:** Give the check box fixture its required default ([#916](https://github.com/ChristopherVR/ooxml/issues/916)) ([1b2277c](https://github.com/ChristopherVR/ooxml/commit/1b2277c60239cab403b7343936a21c9f4ce8fbfb))
- **docx:** Pass the M-111 line spacing as signed twips ([#981](https://github.com/ChristopherVR/ooxml/issues/981)) ([450e4d3](https://github.com/ChristopherVR/ooxml/commit/450e4d31189570204e7eb64754b444d152cf49bc))
- **docx:** Cover a vertical merge started by an orphan continue cell ([3a794f7](https://github.com/ChristopherVR/ooxml/commit/3a794f77b75735a7509e676d97d7685e7576c641))
- **docx:** Expect a page break sharing a run with text to stay editable ([c423547](https://github.com/ChristopherVR/ooxml/commit/c423547da96191469c6692cad920977ea7545314))
- **docx:** Cover a hyperlink and field inside a nested inline control ([#1073](https://github.com/ChristopherVR/ooxml/issues/1073)) ([f92f6c8](https://github.com/ChristopherVR/ooxml/commit/f92f6c85932130448e5898463d54bf4b76d46d39))
- **automation:** Keep the body-only word tools off headers and notes ([#1074](https://github.com/ChristopherVR/ooxml/issues/1074)) ([1770ac9](https://github.com/ChristopherVR/ooxml/commit/1770ac9fe52d72afa33a19b3514187a4085591e6))
- **docx:** Expect an edit inside a nested inline control to save ([#1020](https://github.com/ChristopherVR/ooxml/issues/1020)) ([df04f94](https://github.com/ChristopherVR/ooxml/commit/df04f94238ae1fb63675dae03507dc3d72ffde56))
- **teams:** Verify restored attachment drafts in the client ([a7aa156](https://github.com/ChristopherVR/ooxml/commit/a7aa156ea667943dc34eed81cfe3a68ee2c87351))
- **automation:** Widen the wall-clock bound of the worst accepted regex ([3872a6c](https://github.com/ChristopherVR/ooxml/commit/3872a6c3909699de0cde0ed2ccbc50c90960c658))
- **docx:** Reverse comment anchors without an ES2023 array method ([21e6621](https://github.com/ChristopherVR/ooxml/commit/21e66212128b5c4490ec7a27e6a79bce70213333))
- **docx:** Fix the sanitising and regex shapes code scanning flags ([70ed263](https://github.com/ChristopherVR/ooxml/commit/70ed2634a4e8000d4f344e14b695f04677e6d1f6))

### Styling

- **docx:** Put changedBlocks' doc comment back on it ([#955](https://github.com/ChristopherVR/ooxml/issues/955)) ([39f2af6](https://github.com/ChristopherVR/ooxml/commit/39f2af66b3aec84156f5c0b84da5dc5e4c3de4a9))
- **docx:** Format the files merged in sweep w1 ([39fb1f4](https://github.com/ChristopherVR/ooxml/commit/39fb1f4086d5f1c250d77d5ec5031dda208b3312))
- **docx:** Move adaptTable's doc comment back onto it ([#987](https://github.com/ChristopherVR/ooxml/issues/987)) ([76a5187](https://github.com/ChristopherVR/ooxml/commit/76a5187978ca33eda162faaccb3bd4129a0072a3))
- **docx:** Drop the blank line #1000 left at the end of paragraph-properties.ts ([8c7ed90](https://github.com/ChristopherVR/ooxml/commit/8c7ed903bfed19bb24b90212a151b9e15228342f))
- **docx:** Wrap the page resize line of the splice test ([#1007](https://github.com/ChristopherVR/ooxml/issues/1007)) ([74e5bb5](https://github.com/ChristopherVR/ooxml/commit/74e5bb5aa4678bcf64ede3cfed5f1083e663c8c0))
- **docx:** Format the files merged in sweep w2 ([8312709](https://github.com/ChristopherVR/ooxml/commit/831270906fe0b2045892786b358ec10fd10c9e6d))
- **docx:** Format the glow and reflection line room files (#1052, #1053) ([371bdb3](https://github.com/ChristopherVR/ooxml/commit/371bdb32498f951a8a20cb0612d050345ce00f76))
- **docx:** Format the run split stack (#1056, #1059, #1061) ([9dd8c60](https://github.com/ChristopherVR/ooxml/commit/9dd8c60bf38dca917b956b72bae4ad3968619e96))
- **docx:** Give placeTable back its doc comment and format ([#1070](https://github.com/ChristopherVR/ooxml/issues/1070)) ([42de63b](https://github.com/ChristopherVR/ooxml/commit/42de63b7eadb9f440256f8911b2b36d528f23faf))
- **docx:** Format story-margins.ts ([#1062](https://github.com/ChristopherVR/ooxml/issues/1062)) ([bc589fc](https://github.com/ChristopherVR/ooxml/commit/bc589fca740d1b20ae5217f35b783a51fb577526))
- **docx:** Format the space-after-above-notes files ([#1067](https://github.com/ChristopherVR/ooxml/issues/1067)) ([1f8676f](https://github.com/ChristopherVR/ooxml/commit/1f8676f9bb70ed8931acc341054fad85757e2950))
- **automation:** Format the template file tools ([#1078](https://github.com/ChristopherVR/ooxml/issues/1078)) ([6ec27b8](https://github.com/ChristopherVR/ooxml/commit/6ec27b81c8d3086eacc361923b67c559848c79f4))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 16 updates ([75abde9](https://github.com/ChristopherVR/ooxml/commit/75abde939b14d6b21d8dfeeaccef1dd6720eaa35))
- **deps:** Bump prosemirror-view to 1.44.x ([e2c59cc](https://github.com/ChristopherVR/ooxml/commit/e2c59ccc6255a4486532a62e291b87214ccdb81c))

## [2.15.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.15.0) - 2026-12-08

### Features

- **docx:** Materialize more native Word built-in styles ([bb39d9b](https://github.com/ChristopherVR/ooxml/commit/bb39d9b10248c88c2c26d92374c79b1f478746b2))
- **docx:** Materialize native index and reference styles ([633f05c](https://github.com/ChristopherVR/ooxml/commit/633f05c5f6013f770c66fa8bec2a89bc2f7668b9))
- **visio:** Recalculate Gregorian ShapeSheet date parts ([e9e407d](https://github.com/ChristopherVR/ooxml/commit/e9e407dec7220815eab6c1f1475b898d229c7993))
- **docx:** Preserve twelve more native Word built-in styles ([b42164e](https://github.com/ChristopherVR/ooxml/commit/b42164ea6db3c9b7a07653cb1b3f868a095cbb9f))
- **docx:** Add native Word HTML-derived built-in styles ([4f432e1](https://github.com/ChristopherVR/ooxml/commit/4f432e1a4a40fd1de13131532d64472c5b9bbab6))
- **docx:** Track header and footer text in document comparisons ([670b700](https://github.com/ChristopherVR/ooxml/commit/670b70023aeadfb5474b5cd91beebfa527ed453d))
- **docx:** Track aligned paragraph formatting in comparisons ([67a7f27](https://github.com/ChristopherVR/ooxml/commit/67a7f27c9085463c2fb2795a4ec8f05f93c741b1))
- **docx:** Compare referenced footnote and endnote stories ([0de14e6](https://github.com/ChristopherVR/ooxml/commit/0de14e68dbc472b52b1949a324bfe11742cb362d))
- **docx:** Track paired table and section properties in comparisons ([05d9918](https://github.com/ChristopherVR/ooxml/commit/05d991886f63aa0289bfae74622cc783dcd2c7ae))
- **docx:** Pair whole paragraph move revisions in comparisons ([e82da10](https://github.com/ChristopherVR/ooxml/commit/e82da10ea1c8cb164379a8e245846cc0b2b5833b))
- **docx:** Compare text in matched Word drawing stories ([c176ed0](https://github.com/ChristopherVR/ooxml/commit/c176ed0b21aa490a15852b7253330eba64c1b1d1))
- **docx:** Compare added and removed default header stories ([9182a07](https://github.com/ChristopherVR/ooxml/commit/9182a07afd2fe31ed7a552f6828175b22d41ab5e))
- **docx:** Compare enabled first and even header stories ([3bb97ac](https://github.com/ChristopherVR/ooxml/commit/3bb97aca61b9e7eacc95d14b221239d1f86410ca))
- **pptx:** Round-trip the presentation media-controls setting ([99bdc4d](https://github.com/ChristopherVR/ooxml/commit/99bdc4dd9510d68627a5785473d0ade4148f7e1c))
- **visio:** Recalculate ShapeSheet hyperbolic functions ([d628498](https://github.com/ChristopherVR/ooxml/commit/d628498707b7a7bff2b13b38efdf52067e59307b))
- **docx:** Compare plain header and footer inheritance changes ([d50815d](https://github.com/ChristopherVR/ooxml/commit/d50815d45df1a8e4ac38125c1c697f5e3146a0ba))
- **xlsx:** Convert workbooks and templates in Save As ([2d96bf1](https://github.com/ChristopherVR/ooxml/commit/2d96bf19e7ddf8193d9fb7bbdccb30f8a59e079e))
- **docx:** Compare conflicting shared plain header stories ([f529073](https://github.com/ChristopherVR/ooxml/commit/f529073475a2ec30c3c257e723f41e4839773075))
- **pptx:** Round-trip the native laser pointer color ([880bdc2](https://github.com/ChristopherVR/ooxml/commit/880bdc26f4ff4135f8e4304a77b1650a093f9f9c))
- **pptx:** Round-trip browsed slide-show status bar settings ([07abf8f](https://github.com/ChristopherVR/ooxml/commit/07abf8f761416d2bc36c9716b000496c6e889254))
- **visio:** Recalculate scalar ShapeSheet BITNOT ([114e525](https://github.com/ChristopherVR/ooxml/commit/114e525f4f53ab9cd04205e743c4abf84badd794))
- **docx:** Compare simple comments on unchanged body text ([693f13f](https://github.com/ChristopherVR/ooxml/commit/693f13fd47d3b3138edc710bcebd9f7a88ae1203))

### Bug Fixes

- **ui:** Harden PowerPoint and SmartArt name lookups ([0e60773](https://github.com/ChristopherVR/ooxml/commit/0e60773d984cb279a3044cce3c011a4b0e0c86db))
- **docx:** Preserve custom footnote reference marks ([77aa21c](https://github.com/ChristopherVR/ooxml/commit/77aa21ce532b132a229bedd246ca771752aa04bd))
- **chart:** Honor horizontal value-axis crossing at maximum ([ff22642](https://github.com/ChristopherVR/ooxml/commit/ff22642fdb3eede43710483df2975f73ae5f21c7))
- **xlsx:** Preserve declared date and time formats on save ([6699d4e](https://github.com/ChristopherVR/ooxml/commit/6699d4ec0bb819ba11f2e949694a83a597be4ef0))
- **docx:** Use a narrow fallback for Arial Narrow ([b9a9a62](https://github.com/ChristopherVR/ooxml/commit/b9a9a62794a2756c9d48c4b1e974e63b7ff39616))
- **docx:** Preserve float spacing and Word chart axis formatting ([b794e3d](https://github.com/ChristopherVR/ooxml/commit/b794e3d1bc4694c255e7d715a24011e9ea62f691))
- **docx:** Preserve caption spacing and legacy hyphens; align translated docs ([7caba87](https://github.com/ChristopherVR/ooxml/commit/7caba87ac336494f0767fc9600e589c52d2f2ceb))
- **docx:** Align header wrap and paint coordinates for floats ([2dacc61](https://github.com/ChristopherVR/ooxml/commit/2dacc615ddc9ce21c077a2f6f9bd99350755d68d))
- **docx:** Take the room of double edges in merged tables with compound horizontals ([#871](https://github.com/ChristopherVR/ooxml/issues/871)) ([c603c72](https://github.com/ChristopherVR/ooxml/commit/c603c725533dfef6a03d5a4389ebfb2dc7d78c9b))
- **docx:** Preserve outline and shadow on wrapping WordArt ([b2becda](https://github.com/ChristopherVR/ooxml/commit/b2becda0b872e4ec601eb175de7e389eb2a4b343))
- **docx:** Avoid duplicating before-spacing beside own floats ([7ce4e6c](https://github.com/ChristopherVR/ooxml/commit/7ce4e6c666da1749bbe3fd736e9e8e3ee86a1fc5))
- **docx:** Keep footnote references when the first line fits ([ca25db4](https://github.com/ChristopherVR/ooxml/commit/ca25db4fc5915c5932da5818842c4b60baa51b73))
- **pdf:** Keep metafile text searchable beside embedded images ([c214f42](https://github.com/ChristopherVR/ooxml/commit/c214f4201e9d63679b4c90ef2afe72665ae3a986))
- **chart:** Pass only stroke arguments to leader-line styling ([46f41b7](https://github.com/ChristopherVR/ooxml/commit/46f41b7a1720e6bcc0fbafa5c6944253e9409294))
- **docx:** Ignore blank merge continuations in auto-height rows ([#872](https://github.com/ChristopherVR/ooxml/issues/872)) ([fc8c177](https://github.com/ChristopherVR/ooxml/commit/fc8c177b10aff96bc8c8ebb17684b79244670711))
- **docx:** Use normalized row height in continuation guard ([6a31514](https://github.com/ChristopherVR/ooxml/commit/6a3151495860d3d1fdd8787e8b0e0586461c2d4e))
- **ci:** Validate float anchor identity and remove unused import ([72f2c5f](https://github.com/ChristopherVR/ooxml/commit/72f2c5fd138e87831c6288a44bd754d7a5decc7b))
- **docx:** Top align overflowing merged text in a split row ([33f7f95](https://github.com/ChristopherVR/ooxml/commit/33f7f958f660eda178f7f0d436fa310f8bc4c433))
- **docx:** Align patterned table edges to the grid without changing text insets ([fc99aa7](https://github.com/ChristopherVR/ooxml/commit/fc99aa7a4ac2844fd51c4578b170c56f78318d4b))
- **docx:** Reconcile wrap when anchored figures move pages ([eea79d9](https://github.com/ChristopherVR/ooxml/commit/eea79d92be98c94feca600fac40528699f37587f))
- **docx:** Let chained float migrations settle ([0b5ee49](https://github.com/ChristopherVR/ooxml/commit/0b5ee49b933f319c86b50241f71eec4026da82ec))
- **docx:** Keep merged cell widows and top-align continued text ([31aa6b8](https://github.com/ChristopherVR/ooxml/commit/31aa6b87c5372293ea6a6ddd869d7d983f205327))
- **docx:** Clear opposing text boxes before empty paragraph marks ([87c96be](https://github.com/ChristopherVR/ooxml/commit/87c96be69b47bf83ab7ac638d599cd4a69e4442d))
- **docx:** Isolate late oscillating picture wraps ([8e8c0a5](https://github.com/ChristopherVR/ooxml/commit/8e8c0a5d08bdcd19e9314dd8580893e45b92dba7))
- **docx:** Honor keep-next in merged cell pagination ([28c2a75](https://github.com/ChristopherVR/ooxml/commit/28c2a75f36c1f4ceb45af520714412b6a7ec4fdc))
- **docx:** Preserve balanced spaces during justified squeeze ([c4bc4da](https://github.com/ChristopherVR/ooxml/commit/c4bc4da5eb047c30d1e4b4cb3d0eb06918a1a2cd))
- **docx:** Omit bare continuation marks from minimum rows ([7804412](https://github.com/ChristopherVR/ooxml/commit/78044129906a17fb9191da095ff4e5cd96b06730))
- **docx:** Verify one last unsettled wrap migration ([25de581](https://github.com/ChristopherVR/ooxml/commit/25de581b79393c30ac400c633ddb74d4bfccfb76))
- **docx:** Use exact line height for picture wrapping ([987524f](https://github.com/ChristopherVR/ooxml/commit/987524f790c03a8dfc53eced472e32eea4923ed5))
- **docx:** Keep page-edge picture wraps with their anchors ([79ab3e6](https://github.com/ChristopherVR/ooxml/commit/79ab3e6cbc25a7643c90a0dbba8e10c8d23db5e7))
- **docx:** Keep empty marks above legacy floating tables ([748bcef](https://github.com/ChristopherVR/ooxml/commit/748bcef5c019b069bcce869efc82069ff1ff0c37))
- **xlsx:** Keep AutoFilter headers intact on vertical cell shifts ([74170a2](https://github.com/ChristopherVR/ooxml/commit/74170a2ea1c9e08c32a66037b8ea73d32a5b5e63))
- **pptx:** Preserve slide picture background crops in SVG exports ([0b1246b](https://github.com/ChristopherVR/ooxml/commit/0b1246b8953da735729653c8213cd53adcf32513))
- **teams:** Distinguish overlapping recurring calendar events ([e449deb](https://github.com/ChristopherVR/ooxml/commit/e449deb1c9dfa41cf93518450b3bb47c8e2ce0c3))
- **xlsx:** Refuse inserting cells with an active worksheet filter ([f2b6738](https://github.com/ChristopherVR/ooxml/commit/f2b6738b3a04c004f41e64742b14409ba8270981))
- **pptx:** Place stretched slide backgrounds within authored SVG bounds ([62739c9](https://github.com/ChristopherVR/ooxml/commit/62739c9175868ed956931ad2c6363866fc69bb46))
- **visio:** Recalculate ShapeSheet clock components ([62b2057](https://github.com/ChristopherVR/ooxml/commit/62b2057d5942170798db23eb774b6cf1e2000bce))
- **docx:** Keep exactly fitting lines in split table rows ([9afd4a5](https://github.com/ChristopherVR/ooxml/commit/9afd4a5bc9d90df7e6119e626174ae85ebe0fa0a))
- **pptx:** Honor explicit full-slide picture stretch in SVG ([3f51ec3](https://github.com/ChristopherVR/ooxml/commit/3f51ec3bf73d91273ba530b58aa5cd13687d4d5a))
- **xlsx:** Preserve worksheet filters after shifting cells left ([db88bb4](https://github.com/ChristopherVR/ooxml/commit/db88bb48c5f7bc26eabfb2b88923ccc3fc8605eb))
- **visio:** Refresh ShapeSheet TIME and DATE caches ([1da37d6](https://github.com/ChristopherVR/ooxml/commit/1da37d6be91a330ad20f2aa6548c91037aeb7de8))
- **docx:** Preserve measured percentage shares for merged table cells ([aeb010f](https://github.com/ChristopherVR/ooxml/commit/aeb010f7fcd8e388a6343c616e69f65e375093f6))
- **xlsx:** Preserve filter arrows during inside right inserts ([df26cc1](https://github.com/ChristopherVR/ooxml/commit/df26cc1d9ce319ff9f295678f77756c4a614e766))
- **visio:** Recalculate native ShapeSheet remainder formulas ([a54ed2a](https://github.com/ChristopherVR/ooxml/commit/a54ed2afeb4e46de8f005445d84aa0bae4679426))
- **pptx:** Preserve tiled slide backgrounds in SVG exports ([de7282a](https://github.com/ChristopherVR/ooxml/commit/de7282a83a01d99db4cd27afe299185d9f9e7b12))
- **docx:** Scan flat OpenDocument root attributes in linear time ([5624ae8](https://github.com/ChristopherVR/ooxml/commit/5624ae8d030645bbaa4f4e06bdec11edebf4a71e))
- **word:** Center legacy lines beside floating tables ([453e03a](https://github.com/ChristopherVR/ooxml/commit/453e03a71d9e45754de7c574d0075c7f1672a160))
- **pptx:** Omit unset options from SVG tile geometry ([551f01f](https://github.com/ChristopherVR/ooxml/commit/551f01f49422f85e139ada81b3117ba5b5ccf24b))
- **pptx:** Crop tiled slide backgrounds in PDF exports ([da55925](https://github.com/ChristopherVR/ooxml/commit/da55925a2d76069aa87764ae0c0a568a33f96417))
- **xlsx:** Protect filtered tables from partial vertical shifts ([5935553](https://github.com/ChristopherVR/ooxml/commit/5935553545754e49180afb80bfb2123fd1a87e0f))
- **visio:** Recalculate scalar ShapeSheet TRUNC precision ([a3671a5](https://github.com/ChristopherVR/ooxml/commit/a3671a5cb7566d4b91e0599be982552d3bde543a))
- **docx:** Keep the text after a tab that ends at the right limit on its line in mode 14 ([79d67db](https://github.com/ChristopherVR/ooxml/commit/79d67dbf32cf103fd5f0bd7d3894e4682ebde45e))
- **docx:** Retain text after a space at a legacy tab limit ([2a56f37](https://github.com/ChristopherVR/ooxml/commit/2a56f379093389005ce986ee413082d294a7b8cd))
- **docx:** Merge legacy right-limit tab handling ([#874](https://github.com/ChristopherVR/ooxml/issues/874)) ([390aace](https://github.com/ChristopherVR/ooxml/commit/390aacee329dcdc330d9cd1482ad8ea9f723658f))
- **pptx:** Validate geometry at the slide SVG boundary ([ede33ec](https://github.com/ChristopherVR/ooxml/commit/ede33ece3a192387f31d06c3df144f8b0177d60d))
- **xlsx:** Move whole tables on horizontal cell shifts ([227572b](https://github.com/ChristopherVR/ooxml/commit/227572b7e9b93fced993d668edcec2954d624644))
- **visio:** Recalculate scalar ShapeSheet INTUP ([3937f42](https://github.com/ChristopherVR/ooxml/commit/3937f42796b340993a15bbd41793d7f1648c8612))
- **xlsx:** Keep worksheet filters intact on right shifts ([0087c4d](https://github.com/ChristopherVR/ooxml/commit/0087c4dd8b4f9a4d38dacdc9ef130c5e91756022))
- **visio:** Match native scalar multiple rounding ([b051564](https://github.com/ChristopherVR/ooxml/commit/b05156473f7ad0a6d0404d5d5ce44eac5d2879e5))
- **docx:** Preserve original comments on deleted comparison text ([c7cbc27](https://github.com/ChristopherVR/ooxml/commit/c7cbc2728afd577f7e2f549d188242001c906766))
- **pptx:** Harden SVG viewport and picture attributes ([43a360d](https://github.com/ChristopherVR/ooxml/commit/43a360ddb7e14802bc09f48cb2aa7d1b7451b8fd))
- **xlsx:** Preserve Excel templates on save ([1def9f9](https://github.com/ChristopherVR/ooxml/commit/1def9f953baf6cdab5efbebaa3e085b8dec52a98))
- **teams:** Resume incomplete shared file uploads ([fa0da14](https://github.com/ChristopherVR/ooxml/commit/fa0da14d0f78044582720d612078b2160901d3a6))
- **docx:** Wrap tightly around the outline of a turned shape ([#878](https://github.com/ChristopherVR/ooxml/issues/878)) ([db8830c](https://github.com/ChristopherVR/ooxml/commit/db8830ce387409ee4bee77b17d2c6ecf067dc76e))
- **pdf:** Preserve rounded relative metafile clips ([58d60dc](https://github.com/ChristopherVR/ooxml/commit/58d60dc7dc7fb339d9ba90eef387d8ce33e958e7))
- **docx:** Make a last line of wrapped tabs as tall as the paragraph mark ([#877](https://github.com/ChristopherVR/ooxml/issues/877)) ([fe456d3](https://github.com/ChristopherVR/ooxml/commit/fe456d380dc62edc87f2c7d7fad1ecf265eaa683))
- **docx:** Allow-list inherited comparison story writes ([edad01e](https://github.com/ChristopherVR/ooxml/commit/edad01e14bf938ab2dc41019f6ad901e7644b48b))
- **visio:** Recalculate mixed-coordinate ATAN2 ([96cd4b7](https://github.com/ChristopherVR/ooxml/commit/96cd4b7ff8cf6cd0e3648a632c03a00755742531))
- **xlsx:** Remove worksheet filters when deleting their header ([2d6e6b0](https://github.com/ChristopherVR/ooxml/commit/2d6e6b0b8344d8bbf739543b82925e41eb3f891f))
- **docx:** Write tracked changes inside standalone VML text boxes ([0bbb5a6](https://github.com/ChristopherVR/ooxml/commit/0bbb5a63cca2c338bff568e91333e91d6ec6796d))
- **email:** Bound pictures embedded in HTML exports ([ee0e034](https://github.com/ChristopherVR/ooxml/commit/ee0e0342d1f3bd91cbdbf4548a6601cc6af77ea8))
- **xlsx:** Delete single worksheet filter header rows as Excel does ([5ac8046](https://github.com/ChristopherVR/ooxml/commit/5ac804630eee49b6703dc8f88d9bb549299d09c5))
- **docx:** Write an underscore tab leader as characters on the leader grid ([da49e11](https://github.com/ChristopherVR/ooxml/commit/da49e112642f61633589ed2ffc9c3178b95dd603))
- **docx:** Stop an AutoFit cell maximum at 22 inches ([19e6829](https://github.com/ChristopherVR/ooxml/commit/19e68295b8f8ae0c13ed94a71cb925dd555e60ed))
- **docx:** Reserve the authored width of dotted and dashed cell edges ([4b15a98](https://github.com/ChristopherVR/ooxml/commit/4b15a985db230122f855b934b6773fd76871eafe))
- **docx:** Keep widened spaces out of the justified stretch ([d3d741e](https://github.com/ChristopherVR/ooxml/commit/d3d741e2c156615ad650603dd7fd29d9cf265f56))
- **docx:** Move an empty mark below a legacy floating table its spacing after reaches ([455cea4](https://github.com/ChristopherVR/ooxml/commit/455cea4d3a81113bbd905c0019668739df966c24))
- **docx:** Keep the closing border below a merged cell cut at a page break ([7dd28d8](https://github.com/ChristopherVR/ooxml/commit/7dd28d8bf8db27fd7a30460aebcfaf8260a9ade6))
- **docx:** Fit a legacy last line above a top-and-bottom drawing with its spacing after ([a433c3b](https://github.com/ChristopherVR/ooxml/commit/a433c3b0b7b72a30a82eb460da99f5f575b68a04))
- **docx:** Move a mode 14 reference line unless that carries its paragraph's whole part ([5edceb0](https://github.com/ChristopherVR/ooxml/commit/5edceb084e900c69bff3d83ee6d6f3efb147ca6a))
- **docx:** Keep two lines of a note paragraph on each side of a page break ([7bdfb23](https://github.com/ChristopherVR/ooxml/commit/7bdfb239962db96e5fceb178cb44e31149e1d6a3))
- **docx:** Keep a legacy last line beside a wrapped picture above the bottom margin with its spacing after ([7981417](https://github.com/ChristopherVR/ooxml/commit/7981417ff45d8d1d12bbaec1023ea07b285415fe))
- **docx:** Fit and style 3-D pie charts in Word PDF export ([375f0e9](https://github.com/ChristopherVR/ooxml/commit/375f0e9166893b64045549d417b7bbd9e4934ecb))
- **xlsx:** Delete visible rows when shifting across a filter header ([bb3b760](https://github.com/ChristopherVR/ooxml/commit/bb3b760a4b04197d090600ea6e9c6dd860915fa1))
- **docx:** Settle oscillating picture anchors with verified reservations ([f44f2b0](https://github.com/ChristopherVR/ooxml/commit/f44f2b0992f81a78ab2ca91e790cf5a9747dbbfd))

### Refactor

- **docx:** Compare wrap anchor ownership once ([61a0213](https://github.com/ChristopherVR/ooxml/commit/61a021364251677f9776988b0de8c177cd979ca6))
- **xml:** Share byte-order classification with native consumers ([3b24095](https://github.com/ChristopherVR/ooxml/commit/3b24095bad1d66e533e0e83a0eb4738feb5a843a))
- **xml:** Share lenient encoding decoders ([abadce7](https://github.com/ChristopherVR/ooxml/commit/abadce7babd6c2f5d1417de71ccc8224ebc7822c))
- **opc:** Isolate ZIP directory end discovery ([7e28914](https://github.com/ChristopherVR/ooxml/commit/7e289145d57b5c37d8590a2d33c9747997f22aaa))
- **opc:** Share checked ZIP field readers ([92a5586](https://github.com/ChristopherVR/ooxml/commit/92a5586ea9d6a25aa4ef727f95beccb4928855a4))
- **opc:** Isolate strict ZIP name decoding ([d5bd818](https://github.com/ChristopherVR/ooxml/commit/d5bd818cc4950aaf93dca33ee5df80f5b7b912e1))

### Documentation

- **docx:** Record remaining native float placement difference ([d1eb64c](https://github.com/ChristopherVR/ooxml/commit/d1eb64c42d16de370e2cb50334550805b71a2aac))

### Testing

- **pdf:** Verify searchable EMF captions alongside native-resolution bitmaps ([44176f9](https://github.com/ChristopherVR/ooxml/commit/44176f962081e349ece0b155724853d58b7a20c3))
- **docx:** Export a generated screenshot wrap-cycle document ([2707841](https://github.com/ChristopherVR/ooxml/commit/27078414716eb2072830f83e3e60642202d62aa6))
- **docx:** Check in the reproducible float-cycle fixture ([60aef75](https://github.com/ChristopherVR/ooxml/commit/60aef75b16a012b1f937c04517d6ac60d8d5d021))

## [2.14.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.14.1) - 2026-12-07

### Bug Fixes

- **docx:** Give the rest of a full-width AutoFit table to columns that only merged cells cover ([2414f7e](https://github.com/ChristopherVR/ooxml/commit/2414f7e7ea27a29c1100078fd3b574c5c12bfa59))
- **docx:** Draw each small-caps piece at its planned place instead of stretching it to the word ([8c0ed44](https://github.com/ChristopherVR/ooxml/commit/8c0ed4495cd60dfa7d58557670f728cf71a018d9))
- **docx:** Preserve layout for merged borders and auto-sized checkboxes ([2abcb47](https://github.com/ChristopherVR/ooxml/commit/2abcb47fa20d7cc3a6efd26cc621d26601a33e6f))
- **docx:** Centre inner vertical cell borders on their gridline in tables without an outer frame ([07533c2](https://github.com/ChristopherVR/ooxml/commit/07533c2f4a0f6eccd07d1f202eb56ba3ab761c43))
- **docx:** Let a centred legacy table without preferred widths take both cell margins ([2049b99](https://github.com/ChristopherVR/ooxml/commit/2049b9920ea62edfc3bf86208650628193bf30ab))
- **xlsx:** Print the standard row Excel computes, not the saved default height ([9d1c3e8](https://github.com/ChristopherVR/ooxml/commit/9d1c3e805aed73486036a709a913b7ecd934b556))
- **xlsx:** Show built-in day and month formats the way Excel does in a locale ([32cf862](https://github.com/ChristopherVR/ooxml/commit/32cf8620a9f417f7630ab1140ffcc5ba456d39b0))
- **docx:** Start an all-header table in place before mode 15 ([935e774](https://github.com/ChristopherVR/ooxml/commit/935e774a2ca3916b6a6f3873d4c4aeb18ab68747))
- **docx:** Drop contextual spacing before a nested table that starts with the same style ([d651a0f](https://github.com/ChristopherVR/ooxml/commit/d651a0f47ac9df5ae68fd97228b729e605a50b92))
- **docx:** Squeeze balanced spaces as Word does before mode 15 ([e772e6e](https://github.com/ChristopherVR/ooxml/commit/e772e6e289a433c622101ac03de466f53fe018d3))
- **docx:** Squeeze a justified line to keep a word joined by a nonbreaking hyphen ([12fca88](https://github.com/ChristopherVR/ooxml/commit/12fca8818a176b939bf892dabf1a962af3505ef6))
- **docx:** Keep the outer borders inside a percentage table width from mode 15 ([537d820](https://github.com/ChristopherVR/ooxml/commit/537d8205e1427c789989a80ba9aec1985b4ffead))
- **docx:** Set the rest of a split row at the top of its cells ([385c678](https://github.com/ChristopherVR/ooxml/commit/385c67854f2841163461250209a9ab9bd768c4f7))
- **docx:** Keep the bordered frame for a row that extends past the row above ([f035fa6](https://github.com/ChristopherVR/ooxml/commit/f035fa67924144480777f2aef5b6de03cf9d30f3))
- **xlsx:** Keep dates across date systems on paste ([7e53a4d](https://github.com/ChristopherVR/ooxml/commit/7e53a4d13dbfc7da8db923c097857dd3b757b26b))
- **xlsx:** Remove a slicer with the table, column or sheet it needs ([87f1a16](https://github.com/ChristopherVR/ooxml/commit/87f1a16530b0d9d2008b28eb0a742c6efad2bba8))
- **xlsx:** Leave hidden rows and columns out of a sheet's printed range ([5d3e403](https://github.com/ChristopherVR/ooxml/commit/5d3e4036c5822e229774558a02ca721a3866f1e7))
- **xlsx:** Preserve clipboard dates, slicer IDs and printed grids ([53c8ad4](https://github.com/ChristopherVR/ooxml/commit/53c8ad409166a31f5ab6a87cdb158c93a4d2234a))
- **docx:** Move a row whole when one of its cells keeps no line on the page ([0354967](https://github.com/ChristopherVR/ooxml/commit/0354967e6d2f81ea55f70cf9045598f414219554))
- **docx:** Ignore the content of a cell that continues a vertical merge ([9418ced](https://github.com/ChristopherVR/ooxml/commit/9418ced7f0cdf1e9c73815f8c4953173a8f90db9))
- **docx:** Keep a last line and its spacing after clear of a floating table before mode 15 ([26e9e8f](https://github.com/ChristopherVR/ooxml/commit/26e9e8fcc563a4ab785f1138835e452eda312bc9))
- **docx:** Preserve row moves, effective spacing and vertical merges ([c94fc4f](https://github.com/ChristopherVR/ooxml/commit/c94fc4fe71ca8acf390df21f95d8f2023fcd7a5c))
- **docx:** Take the room of double edges and spanned rows in a nested table ([4797141](https://github.com/ChristopherVR/ooxml/commit/47971410a902058eb9d6a522bcb230b3533d935a))
- **docx:** Give an auto-sized check box the line of its run's font ([19ea3f5](https://github.com/ChristopherVR/ooxml/commit/19ea3f5031eb9f4c00ee3d4dbe4e2c167a1a80b4))
- **docx:** Take the room of double edges in merged body tables ([ff98a27](https://github.com/ChristopherVR/ooxml/commit/ff98a27026b0eae29bcecc5bb0f5e7b801263b9c))
- **docx:** Repeat the rows a table style region marks as header rows ([8ff8237](https://github.com/ChristopherVR/ooxml/commit/8ff82378c0ca63d76024ffcb612fd0fdb33e6dbd))
- **docx:** Raise and lower inline pictures by their run position ([c4676de](https://github.com/ChristopherVR/ooxml/commit/c4676deaa9a926ce14fbb070c2cab922278b17a4))
- **docx:** Put sections on the side their page number gives ([ef3e0fe](https://github.com/ChristopherVR/ooxml/commit/ef3e0fe4f7c7bee30866d9dacd1ad1859870f838))
- **docx:** Draw list numbers with the level's figure spacing and form, else the paragraph's ([551bb14](https://github.com/ChristopherVR/ooxml/commit/551bb143e72196c0917d73b533ccb48c75e31d73))
- **docx:** Number and bullet the lists in footnotes and endnotes ([3f7b32a](https://github.com/ChristopherVR/ooxml/commit/3f7b32ada0ba1c25598f1da65f0c3d7649c5b76a))
- **docx:** Leave the grid columns that w:gridBefore and w:gridAfter skip ([698b8be](https://github.com/ChristopherVR/ooxml/commit/698b8be446959fc2c2facab21b0ae9166ce70ffc))
- **docx:** Apply the cell margins of conditional table style regions ([fe33fb9](https://github.com/ChristopherVR/ooxml/commit/fe33fb930fbda8ad0edb0d45a55fb40ca6078e83))
- **docx:** Verify table layout, run positions and page-side numbering ([2eba341](https://github.com/ChristopherVR/ooxml/commit/2eba341f6b718bea0f53d4337609403616177006))
- **docx:** Size AutoFit columns from the first-line indent ([643a7ef](https://github.com/ChristopherVR/ooxml/commit/643a7ef81b60ae722bdd70c9cf8e63ddfb04420b))
- **docx:** Size AutoFit first-line indents without clipping bordered cells ([7ccff45](https://github.com/ChristopherVR/ooxml/commit/7ccff45818cda217762cfed072370e1bb2adaa23))
- **ci:** Restore strict table layout typing and explicit header coverage ([a3413d0](https://github.com/ChristopherVR/ooxml/commit/a3413d0b1ae79b0f39dd59bfab7f7f3f2db9b7de))
- **docx:** Leave a blank page when a break in its own paragraph does not fit ([0f6c457](https://github.com/ChristopherVR/ooxml/commit/0f6c457b819dc567e763cb1a79f1de8465a3acbb))
- **docx:** Spread a merged cell over the preferred widths that already hold it ([c8ea2aa](https://github.com/ChristopherVR/ooxml/commit/c8ea2aa16f17cbd31b3cc149bd678f9bfb4d5264))
- **docx:** Preserve page-break intent and merged-column AutoFit (#802, #842) ([7ba5ae4](https://github.com/ChristopherVR/ooxml/commit/7ba5ae4d9a330e1f3599ba63f902c2c61ff106a8))
- **security:** Harden workbook limits and dedicated-worker handoff (#449, #448) ([7b1b6a6](https://github.com/ChristopherVR/ooxml/commit/7b1b6a6d8eb0295eda4501478ede7450dd268a75))
- **chart:** Read file-supplied names from own properties only ([273dd7c](https://github.com/ChristopherVR/ooxml/commit/273dd7c22b543be18a6a9ba4ecdf6b987c0ae55e))
- **diagram:** Read file-supplied names from own properties only ([ba51e83](https://github.com/ChristopherVR/ooxml/commit/ba51e83bd1ceb73d4b75075f5fb49357a3b2bd60))
- **visio:** Read file-supplied names from own properties only ([cc4644d](https://github.com/ChristopherVR/ooxml/commit/cc4644d9b647cba5ffd43e19f8aa249c38a2324e))
- **opc:** Read signature digest algorithms from own properties only ([5b11d45](https://github.com/ChristopherVR/ooxml/commit/5b11d4549a236e65995e7c95041a7803873baa8d))
- **teams:** Read attachment extensions from own properties only ([b845b00](https://github.com/ChristopherVR/ooxml/commit/b845b00c74972cb6751b5a8ed891fac7d41ee04f))
- **pptx:** Read file-supplied names from own properties only ([efaaf6d](https://github.com/ChristopherVR/ooxml/commit/efaaf6dd110c2d328b5914a782ee818353f24069))
- **security:** Integrate own-key guards across Office readers ([ae96c83](https://github.com/ChristopherVR/ooxml/commit/ae96c83c51b234e360cd234f177ed84a6ae08084))

## [2.14.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.14.0) - 2026-12-07

### Features

- **vba:** Add the VBA project model and the macro run protocol ([9bd945b](https://github.com/ChristopherVR/ooxml/commit/9bd945badee63ccf60259ca82ca5cebc93252cdd))
- **vba:** Wire macro sessions into the Office suite ([6df5c3c](https://github.com/ChristopherVR/ooxml/commit/6df5c3c3884fd440b358e3a9e195d7f1a3659c0b))
- **vba:** Expose Office objects and standalone PowerPoint macros ([7652bb8](https://github.com/ChristopherVR/ooxml/commit/7652bb87e00f9c5095fe2e51804b0694a8846e1d))
- **xlsx:** Add R1C1 reference style ([790ebe9](https://github.com/ChristopherVR/ooxml/commit/790ebe9e452b9070480f673f57541c057b4fa308))
- **ui:** Add data import settings for Excel, Word and Visio ([bcfd15f](https://github.com/ChristopherVR/ooxml/commit/bcfd15f22ad7a067ee60f1560990db147af23b2c))
- **office:** Add working proofing options ([7410409](https://github.com/ChristopherVR/ooxml/commit/7410409af3467ae222701df33ed95a6dca867c1c))
- **office:** Add AutoRecover save settings ([153c15f](https://github.com/ChristopherVR/ooxml/commit/153c15faf79c0b9434b965b0724ea91ae60a541e))
- **ui:** Customize the quick access toolbar in word and excel ([70bcce9](https://github.com/ChristopherVR/ooxml/commit/70bcce90c6764b382a2124bfd32c86615410ffcd))
- **vba:** Surface macro consent and expand document objects ([807a3e1](https://github.com/ChristopherVR/ooxml/commit/807a3e154926a084c75a1cf997db3e77a8342f80))
- **ui:** Manage add-ins and show macro policy in options ([8d7548f](https://github.com/ChristopherVR/ooxml/commit/8d7548f59234348e7b0e701fcb90635cda257bdc))

### Bug Fixes

- **xlsx:** Print every page of a sheet with print titles ([33be6d2](https://github.com/ChristopherVR/ooxml/commit/33be6d270bd7f07913d4513197145290aef74f1a))
- **xlsx:** Size default columns from the sheet's base column width ([2ccb9bd](https://github.com/ChristopherVR/ooxml/commit/2ccb9bd0fb73cde18f574dd79b5edae681e2e850))
- **xlsx:** Size automatic rows of 8 pt text to Excel's rows at 96 dpi ([3e6fc35](https://github.com/ChristopherVR/ooxml/commit/3e6fc35445a8fe26078630d5b2bb29b65e2b1990))
- **xlsx:** Print centred text past the last column once it nearly fills its cell ([40ae94a](https://github.com/ChristopherVR/ooxml/commit/40ae94a5bb10fdefe98f64261731c2a13b6482c8))
- **xlsx:** Number pages on across the sheets of a workbook export ([df44572](https://github.com/ChristopherVR/ooxml/commit/df44572d6a732af875a09d17d5e1ac29bcbaeda3))
- **xlsx:** Preserve print titles with continuous page numbers ([465636b](https://github.com/ChristopherVR/ooxml/commit/465636b2418e0f7fc990246a214cd2111c768c7a))
- **vba:** Tie a run deadline's pauses to the run that made them ([4614af8](https://github.com/ChristopherVR/ooxml/commit/4614af84f6a4067811983ee07aa90f51f377def0))
- **vba:** Bound worker requests and close disposed macro sessions ([0502fa5](https://github.com/ChristopherVR/ooxml/commit/0502fa5f90cf1ea501512640431e9f4defe2a509))
- **vba:** Use the loaded PowerPoint part for macro trust ([8125940](https://github.com/ChristopherVR/ooxml/commit/8125940a53956e87b1e6146074e0851ce09140c0))
- **vba:** Build the sandbox worker from source in the suite ([e60ca8c](https://github.com/ChristopherVR/ooxml/commit/e60ca8c73fb00c5ec16fcc57a049e3e99fe1895e))
- **vba:** Register the Word Macros command and update the editor manifest ([8cfcbee](https://github.com/ChristopherVR/ooxml/commit/8cfcbee687137c500c080a79e65f5668b088c22e))
- **docx:** Restore pagination for omitted headers and Thai forms ([e049250](https://github.com/ChristopherVR/ooxml/commit/e049250466677dca1eb021d6b921fb9842772dc5))
- **docx:** Preserve saved widths of over-wide fixed tables ([c29ea88](https://github.com/ChristopherVR/ooxml/commit/c29ea883e586fb3ce35bba3a9dd31a7b64e36f4a))
- **docx:** Scale tab leader cells with the tab's character scale ([358bd37](https://github.com/ChristopherVR/ooxml/commit/358bd375c1788b8e75dadc88497bd2f6d3a65db8))
- **docx:** Place legacy tables like Word with or without a saved mode or indent ([c2c2181](https://github.com/ChristopherVR/ooxml/commit/c2c218146d454ba2b4fadcf9a47bcc0530f86f0d))
- **docx:** Draw legacy check boxes as outlines in the PDF ([f1becde](https://github.com/ChristopherVR/ooxml/commit/f1becde5b569c0d8163650688f7beb8f311b16a0))
- **docx:** Keep a squeezed line beside a float in its natural order ([9f481dd](https://github.com/ChristopherVR/ooxml/commit/9f481dd087fb0388deabe0f8e1efc4468c6a8c0a))
- **xlsx:** Break the whole page at a manual break that spans only some cells ([a92a2e7](https://github.com/ChristopherVR/ooxml/commit/a92a2e79e51162b3dc8e2f44ea204e95303fc208))
- **xlsx:** Give the PDF export page and cell bounds of its own, past the preview's ([9d7151d](https://github.com/ChristopherVR/ooxml/commit/9d7151d4710c8e92ac895a56363e5c015410ff93))
- **docx:** Stop at a hanging indent just before a custom tab stop ([9d49fa4](https://github.com/ChristopherVR/ooxml/commit/9d49fa4fb7ebdf8b6df32a8f1a9560704a887e71))
- **docx:** Give a legacy check box the line height of its font ([19cfab3](https://github.com/ChristopherVR/ooxml/commit/19cfab3d1a746d110a3dd7716d56735e63bf1f78))
- **docx:** Drop contextual spacing before a table that starts with the same style ([c61ee66](https://github.com/ChristopherVR/ooxml/commit/c61ee66c6cb7668bc8d5d33b2282d8b759f7d8d7))
- **docx:** Give double vertical cell borders their room before the text ([f6de3e5](https://github.com/ChristopherVR/ooxml/commit/f6de3e53b4b03cb999a17f1dc45247deb2191780))
- **docx:** Do not squeeze spaces that open a justified line ([827d86a](https://github.com/ChristopherVR/ooxml/commit/827d86ad558b02eabd09c97a478a8d15756496b8))
- **docx:** Centre a cell that ends before a row split with its space after ([87deb7c](https://github.com/ChristopherVR/ooxml/commit/87deb7c2fffb1c26fe8013f6ddd09f096d6900e3))
- **docx:** Squeeze legacy lines when the document defaults name a double-byte East Asian font ([15a9597](https://github.com/ChristopherVR/ooxml/commit/15a95971063e92bed241a11899734800d6b9179e))
- **docx:** Size tab leader cells with the tab's character spacing ([6f74ff7](https://github.com/ChristopherVR/ooxml/commit/6f74ff7848582f3552018c3c14102ce65d7759b5))
- **docx:** Fit whole hyphenated words when legacy lines squeeze ([9c7408d](https://github.com/ChristopherVR/ooxml/commit/9c7408d91f42be309e2175409243fb1fc61b3bfc))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 6 updates ([623b2ff](https://github.com/ChristopherVR/ooxml/commit/623b2ff0dd6c82014b074c0786cc6d65a51a94af))

## [2.13.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.13.0) - 2026-12-06

### Features

- **xlsx:** Edit PivotTables with date fields and date filters ([0514583](https://github.com/ChristopherVR/ooxml/commit/05145839747de55435a6041b29c28a8e45499aa4))
- **xlsx:** Offer Date Filters in the Filter PivotTable Field dialog ([21405a1](https://github.com/ChristopherVR/ooxml/commit/21405a198db69870d07fb49113bcaf692907f981))
- **xlsx:** Edit PivotTables with calculated items ([9286b5b](https://github.com/ChristopherVR/ooxml/commit/9286b5b1dba4be111bef6fb26ddb7fe9594a1768))
- **xlsx:** Edit calculated fields beside groups and grouped report filters ([9512302](https://github.com/ChristopherVR/ooxml/commit/95123024dfd909731fc51bc64d2a4c2d0bef4c9e))
- **xlsx:** Connect one slicer to several PivotTables ([22c1bc9](https://github.com/ChristopherVR/ooxml/commit/22c1bc9958c8016427f5ad28e04b21137e2b0082))
- **visio:** Add a font to the drawing's FaceNames when it is first applied ([0f07cfc](https://github.com/ChristopherVR/ooxml/commit/0f07cfc8fb0246afd10b99b24e918fecee0a2ff8))
- **docx:** Add chart styles, colours and quick layout to chart design ([7c95313](https://github.com/ChristopherVR/ooxml/commit/7c95313eecea25cdb6964cb14b0edaa06d8cf83a))
- **docx:** Keep bookmarks at character positions through edits ([60ac9aa](https://github.com/ChristopherVR/ooxml/commit/60ac9aa0f0f2afd40d4115544429f4e586af47f3))
- **docx:** Update fields as Word does, with codes, locks and links ([90d138c](https://github.com/ChristopherVR/ooxml/commit/90d138c7a047464e9861dba4c18b0ab7526d7bc0))
- **docx:** Compute NUMWORDS, NUMCHARS, SECTION, EDITTIME and FILENAME ([1ca2393](https://github.com/ChristopherVR/ooxml/commit/1ca2393c28cbde5a69a970333df72de3f98795a5))
- **docx:** Restructure tables with fields, controls and tracked rows ([e3b2a40](https://github.com/ChristopherVR/ooxml/commit/e3b2a4032a1d341ee1c4d70402e2259d6bd85768))
- **ui:** Add delete and insert cells and split several cells in word ([664ef71](https://github.com/ChristopherVR/ooxml/commit/664ef715894eb095370fc2bf5d761a444fe8c422))
- **docx:** Restructure tables with row offsets, hMerge and custom xml ([f269e09](https://github.com/ChristopherVR/ooxml/commit/f269e09a7be1ff78306afc99302fd7ef514c4e17))
- **docx:** Accept and reject table and section property changes ([1c2d3fa](https://github.com/ChristopherVR/ooxml/commit/1c2d3fab3b698bdec891a2cac72c710dbe88a034))
- **docx:** Track and review section and table property changes ([91180aa](https://github.com/ChristopherVR/ooxml/commit/91180aa7dbf1e2fe3800af8d0965dfde6e0295db))
- **docx:** Draw picture borders, effects, groups and floats like Word ([81e369d](https://github.com/ChristopherVR/ooxml/commit/81e369db93f1f460183278390c1059f5d71a666e))
- **docx:** Store theme references from word's theme colors ([b1209b7](https://github.com/ChristopherVR/ooxml/commit/b1209b770831d9ec0a2947ec60828af506c0d3c3))
- **docx:** Record and review table formatting as Formatted Table ([304ef1e](https://github.com/ChristopherVR/ooxml/commit/304ef1ed4b9368008598b2f66f1ec29d358ab44d))
- **docx:** Read, show and resolve tracked cell insertions and deletions ([657e1d5](https://github.com/ChristopherVR/ooxml/commit/657e1d5bc88a44e611c864ca615a7ca0b5d9f729))
- **docx:** Show formatting balloons and filter markup like Word ([2b31f05](https://github.com/ChristopherVR/ooxml/commit/2b31f05bb0bd996df0bf6384f90b90982522063d))
- **docx:** Draw picture inner shadows in PDF and 3-D in the editor ([f70ea15](https://github.com/ChristopherVR/ooxml/commit/f70ea156591978510c5bbd910fa3a9b9c9221fef))
- **docx:** Wrap and place floating drawings like Word while editing ([c85d64c](https://github.com/ChristopherVR/ooxml/commit/c85d64cef52d4567d0cbd4b32585f903d1cc2785))
- **docx:** Crop pictures with handles, to a shape and to an aspect ratio ([510a32e](https://github.com/ChristopherVR/ooxml/commit/510a32ea4955d7ecff300ed215e23559dba7fb9d))
- **docx:** Offer latent built-in styles as Word 16 does ([e1ab23d](https://github.com/ChristopherVR/ooxml/commit/e1ab23d3a9298c9253717dc55b28b0a6ad0bde3d))
- **docx:** Track inserted and deleted table rows as word does ([31b23f9](https://github.com/ChristopherVR/ooxml/commit/31b23f9a57a2e7da041e7e8e7ceb926ecd303579))
- **docx:** Read, show and resolve legacy list-number changes ([3b58b72](https://github.com/ChristopherVR/ooxml/commit/3b58b728503353d05ea9c926c76c1d67cac216d1))
- **docx:** Export the original view to pdf with list and cell balloons ([b539278](https://github.com/ChristopherVR/ooxml/commit/b5392786d98853d04f67245fe3efc4f3e0c10e64))
- **docx:** Draw picture bevels and camera turns in PDF export ([0097c51](https://github.com/ChristopherVR/ooxml/commit/0097c516cc94cd6c1ee423a5388d4a3d83739caf))
- **docx:** Select and edit one member of a drawing group or canvas ([f49a914](https://github.com/ChristopherVR/ooxml/commit/f49a9144bdf6d9ec8740589dab5171b7d8f03bcd))
- **opc:** Add the shared VBA project package plumbing ([5708865](https://github.com/ChristopherVR/ooxml/commit/5708865abaa9c68f336621379a0bceb7720bb07a))
- **xlsx:** Describe, replace, add and remove the VBA project ([a716ec5](https://github.com/ChristopherVR/ooxml/commit/a716ec5e3686c30a22b79e8465348affb261b684))
- **docx:** Describe, replace, add and remove the VBA project ([6410c54](https://github.com/ChristopherVR/ooxml/commit/6410c54c2d293c3d3711e15dec0efb4f998d1330))
- **pptx:** Describe, replace, add and remove the VBA project ([d02892e](https://github.com/ChristopherVR/ooxml/commit/d02892e72f9c7cc374c5c4daa656cf8d1430ade3))
- **visio:** Describe, replace, add and remove the VBA project ([690ac34](https://github.com/ChristopherVR/ooxml/commit/690ac34988808711db91260914688e7df41aba45))

### Bug Fixes

- **xlsx:** Print the text that overflows past the last used column ([c9fba10](https://github.com/ChristopherVR/ooxml/commit/c9fba10d4bd5b62a7f6534fd4cf99af546bfee4f))
- **xlsx:** Resolve the open code scanning alerts in form controls ([c81958d](https://github.com/ChristopherVR/ooxml/commit/c81958d91b849bf3b2a16c68b37d472d6349b4c9))
- **ui,opc:** Close the gaps the security lint found ([6ed5dd9](https://github.com/ChristopherVR/ooxml/commit/6ed5dd9b82ccb223f465250a5fcefbad74ee6edd))
- **xml:** Give LiteElement removeChild for the xlsx worksheet reader ([f0e182f](https://github.com/ChristopherVR/ooxml/commit/f0e182fef3e2054fe8384f31bc6a070d5b480697))
- **docx:** Match Word's cubic badness arithmetic for justified line squeeze ([6edfde8](https://github.com/ChristopherVR/ooxml/commit/6edfde84f9830ca2085b2a6217f171cf345e81ab))
- **docx:** Leave a keepNext paragraph on its page before a page break ([9e9fbd5](https://github.com/ChristopherVR/ooxml/commit/9e9fbd5d560c4d9d44eb9d6f281e46b47bb9c553))
- **docx:** Read a pdf column beside a logo only from aligned lines ([874fc2c](https://github.com/ChristopherVR/ooxml/commit/874fc2c3ef42cfa7d295aab4a70403dfcd36423c))
- **drawingml:** Take emf-converter 5.0.9 for blank EMF+ text lines ([b0a3b25](https://github.com/ChristopherVR/ooxml/commit/b0a3b255907c8793fec35ac8064b07afcca924b3))
- **docx:** Squeeze legacy lines' spaces to half the average char width ([7b58c1c](https://github.com/ChristopherVR/ooxml/commit/7b58c1c80f7e93e23e4c31bb86a2703c78fa0829))
- **xlsx:** Print wrapped automatic rows with the screen line count ([01f2220](https://github.com/ChristopherVR/ooxml/commit/01f2220a7028c65536850515b57ffae6508754fd))
- **docx:** Wrap WordArt text boxes, then warp them in the PDF export ([18776f8](https://github.com/ChristopherVR/ooxml/commit/18776f846e9799c34376cd1c71803e7d2b55ce62))
- **xlsx:** Match Excel's screen wrap rule and printed line breaks ([425978b](https://github.com/ChristopherVR/ooxml/commit/425978b1439a23faa2d50dd5c9e433a6812137ca))
- **xlsx:** Measure wrap with hinted advances for more fonts and indent ([3f5db20](https://github.com/ChristopherVR/ooxml/commit/3f5db207f3dded0185117d66bba09bf84f4bbba7))
- **ui:** Lay out Excel File > Info like Word's ([4d37d2a](https://github.com/ChristopherVR/ooxml/commit/4d37d2a9fd4560731ac7ffd0725c1ed0d55c2185))
- **xlsx:** Name number group items as Excel 16 does ([58ac8c6](https://github.com/ChristopherVR/ooxml/commit/58ac8c6c2ea83372013382ab2a9069f0b06dfd09))
- **xlsx:** Reveal a cell by whole columns and rows ([5be7f51](https://github.com/ChristopherVR/ooxml/commit/5be7f5169bbdff05a69024cc17cacd37b65a1fb5))
- **xlsx:** Draw built-in table styles in the grid ([b1d6e72](https://github.com/ChristopherVR/ooxml/commit/b1d6e7223e18c34590cee0f4471dafb30f4dc860))
- **ui:** Give Excel ribbon commands and folded groups their icons ([87c84e6](https://github.com/ChristopherVR/ooxml/commit/87c84e606842fb7f74809c73f0331534e0c4b991))
- **xlsx:** List only range names in the name box ([2c523f3](https://github.com/ChristopherVR/ooxml/commit/2c523f36da7884e78563d8d2484cc458237cbb4c))
- **xlsx:** Tidy Excel's Scale to Fit, slicer, Format Cells and Tell me ([638ef51](https://github.com/ChristopherVR/ooxml/commit/638ef51fadb4d650a27d0fd37b4d3f54267d3f49))
- **ui:** Give Add Chart Element its own icon and size the backstage name ([0563f65](https://github.com/ChristopherVR/ooxml/commit/0563f657d7b2d89621760f06c721445b5471318c))
- **chart:** Label text categories with the axis number format ([b412b5a](https://github.com/ChristopherVR/ooxml/commit/b412b5abf6b1f6461e841ec071c4c88629ac4c40))
- **ui:** Drop two imports the ribbon review left unused ([9231bb2](https://github.com/ChristopherVR/ooxml/commit/9231bb29c20a68c5f88b76321364cd14b91003fa))
- **docx:** Keep comment anchors exactly where word wrote them ([3c772b0](https://github.com/ChristopherVR/ooxml/commit/3c772b0d26fb5ff4139bce860633f742142d68c6))
- **docx:** Print balloons and notes for comments at a point ([383ffba](https://github.com/ChristopherVR/ooxml/commit/383ffbae6121137e2d2a768833b31586ddc9f050))
- **ui:** Follow word's edge, delete and paste rules for comments ([3337268](https://github.com/ChristopherVR/ooxml/commit/333726856f78220566ce74b0d7b04597c2466376))
- **docx:** Draw smartart on the page and narrow the placeholder note ([4e96505](https://github.com/ChristopherVR/ooxml/commit/4e96505a9ea78c8b05917ce604d3bc03b8cfd1ae))
- **docx:** Name only the fields an update leaves as saved ([cba7988](https://github.com/ChristopherVR/ooxml/commit/cba7988fe3906224bd799720ee060ab027c36704))
- **docx:** Apply table style precedence the way Word draws it ([5f9479b](https://github.com/ChristopherVR/ooxml/commit/5f9479b313a4fd5cd90580a135aaaebf22779bee))
- **docx:** Break table rows across pages where Word does ([cbf5c21](https://github.com/ChristopherVR/ooxml/commit/cbf5c2121b0a72d89885fc1eeeda531087aef1c1))
- **docx:** Describe what table rendering now models ([a264065](https://github.com/ChristopherVR/ooxml/commit/a264065ce581e0c75a6ac3fcc0eb3ee34fd4dbcf))
- **docx:** Import the relationship reader directly in the section parser ([17c44e4](https://github.com/ChristopherVR/ooxml/commit/17c44e42c8f2a5920278b6ad2d8803821fe57b69))
- **docx:** Match Word's theme tint and shade arithmetic exactly ([2088680](https://github.com/ChristopherVR/ooxml/commit/2088680071894ddbdb9888d9fcd9b5418cd9968f))
- **docx:** Give ascii theme font tokens their slot's script ([233a3d6](https://github.com/ChristopherVR/ooxml/commit/233a3d6d659610dea20d8deab1fa4aed840c3d44))
- **docx:** Draw paragraph shading and underlines in theme colours ([6211624](https://github.com/ChristopherVR/ooxml/commit/6211624f00cb469b8b13ce00b12d3bff1c33333d))
- **docx:** Drop the approximate theme colour load notice ([5ab70ac](https://github.com/ChristopherVR/ooxml/commit/5ab70acab2d53537430eb2b3e868db2ee1c4dbec))
- **docx:** Resolve outline, shadow, emboss and engrave as Word toggles ([eee140f](https://github.com/ChristopherVR/ooxml/commit/eee140f7be8588aaf66aef66b0679e99abf7dd44))
- **docx:** Draw every list number format as Word 16 does ([f327ac7](https://github.com/ChristopherVR/ooxml/commit/f327ac747dd87087fd03e6b0042e4d4fc0a4a928))
- **docx:** Refresh theme colour caches on save after a theme change ([8e4801f](https://github.com/ChristopherVR/ooxml/commit/8e4801fbe478fbd34a5c6e3f5f108bff90c28fda))
- **docx:** Draw text effects, list number decorations as Word 16 ([280d142](https://github.com/ChristopherVR/ooxml/commit/280d142f10a015df4094b2579a8a23b454158591))
- **docx:** Lay fixed tables out on the grid Word rebuilds from tcW ([ca65f63](https://github.com/ChristopherVR/ooxml/commit/ca65f63ae430aa0ebcd4e50afc10aebbd9bb4bae))
- **docx:** Set row text below the row's widest top border ([7363cf8](https://github.com/ChristopherVR/ooxml/commit/7363cf8bd7f12124ec69795355f4689363410dff))
- **docx:** Place cell text and vertical borders as Word does ([da28f96](https://github.com/ChristopherVR/ooxml/commit/da28f96b71d5b30a211d7a85a967de2b4c7c6b03))
- **docx:** Carry vertically merged text across page breaks like Word ([44ef3b7](https://github.com/ChristopherVR/ooxml/commit/44ef3b77574a7928ebfc6ef21dbbb33ce8ae2bc3))
- **docx:** Break over-wide AutoFit words inside the text column ([e9438e8](https://github.com/ChristopherVR/ooxml/commit/e9438e85ece95b2e1cd60bc526fc7e7c6a956d09))
- **docx:** Keep mode-14 floating tables whole as Word does ([4f1e59a](https://github.com/ChristopherVR/ooxml/commit/4f1e59ae15dd353d565d460543967a92974f3569))
- **docx:** Drop the table load notice now tables lay out as in Word ([25b41b5](https://github.com/ChristopherVR/ooxml/commit/25b41b53a0b7f95e3cbabdd5c644d7857d41bb93))
- **docx:** Paint merged and rotated cell line shading as Word does ([18ea853](https://github.com/ChristopherVR/ooxml/commit/18ea8539a001471136a445a8e9d451080bffa4af))
- **docx:** Place simplePos and allowOverlap drawings as Word 16 does ([171201b](https://github.com/ChristopherVR/ooxml/commit/171201b805c42ec2005fe57457bcd613f5104903))
- **docx:** Measure column-relative floats from a narrowed anchor line ([4074e4d](https://github.com/ChristopherVR/ooxml/commit/4074e4d54faecf61a2a80aaf5429beca6734c50d))
- **docx:** Delete and copy comments with their text in yjs rooms ([810a514](https://github.com/ChristopherVR/ooxml/commit/810a514d63692d7e96f8ce89be855714668ceb94))
- **docx:** Move a bookmark cut with its text to where it is pasted ([4ab490a](https://github.com/ChristopherVR/ooxml/commit/4ab490a1c7e4ba381ecc27b850676d0b47c5d0ae))
- **docx:** Keep page colour and page border theme references ([acf1ba7](https://github.com/ChristopherVR/ooxml/commit/acf1ba7917d526d85da210d2bdded05820d2ec94))
- **docx:** Word indent and list changes in balloons as word 16 does ([82c9769](https://github.com/ChristopherVR/ooxml/commit/82c9769199d252cdd8f81c00013aa8a5557ea4aa))
- **docx:** Size fixed tables with percentage cell widths as Word does ([f6e680a](https://github.com/ChristopherVR/ooxml/commit/f6e680a36341ecd45b2cf8bc7a8e9ea5556b1728))
- **docx:** Run cell text beside nested floating tables like Word ([4b72492](https://github.com/ChristopherVR/ooxml/commit/4b72492ad6e54a3269a10b8c895f0d7624ad17ba))
- **docx:** Space the line of an inline chart like a picture's ([95fd608](https://github.com/ChristopherVR/ooxml/commit/95fd608d554d09d9cffb039532f2e2a46dee5b10))
- **docx:** Draw no list marker for a level past the ninth ([d086b21](https://github.com/ChristopherVR/ooxml/commit/d086b214818f388cc128a82a8d65710a7e3861b3))
- **docx:** Keep the line of a section that is only its mark ([531e252](https://github.com/ChristopherVR/ooxml/commit/531e252e9300e415ee4f369fa17e6485005ce8d5))
- **docx:** Link table rows through the first cell's keepNext only ([9cb0dfb](https://github.com/ChristopherVR/ooxml/commit/9cb0dfb40cbb3ea9cad6a187de5b2d1d5f1c4184))
- **docx:** Drop automatic spacing next to an item of the same list ([2a44a95](https://github.com/ChristopherVR/ooxml/commit/2a44a95b1fab39c40fc848e3fca5ccb0dd9ec1d5))
- **docx:** Lay out a line past the page bottom at the width of the next page ([73c8a0e](https://github.com/ChristopherVR/ooxml/commit/73c8a0edb202dc50a26e75ae4018537406b250b5))
- **docx:** Indent the first line of text after a leading page break ([3581210](https://github.com/ChristopherVR/ooxml/commit/3581210252a636ddc4ef8370f230352a34490d64))
- **docx:** Keep AutoFit grid columns that only merged cells cover ([de832f8](https://github.com/ChristopherVR/ooxml/commit/de832f89f744f4ac22de6cec4b795047eab4a30a))
- **docx:** Ignore negative right indents when sizing AutoFit columns ([41c72ff](https://github.com/ChristopherVR/ooxml/commit/41c72ff17fc53e691210c62b5fd32ec820fcd9fa))
- **docx:** Rotate the text of btLr and tbRl cells in floating tables ([7246562](https://github.com/ChristopherVR/ooxml/commit/72465624575d6318be28ea976dc25030f520a1cd))
- **docx:** Write numberInDash page numbers between dashes ([118d550](https://github.com/ChristopherVR/ooxml/commit/118d550d98937a842d6ba339b9d8641d39b435af))
- **docx:** Keep a tab that ends at the right margin on a line with a negative indent ([2719113](https://github.com/ChristopherVR/ooxml/commit/27191136f8278a786ca4ef21de39055d6250fc83))
- **docx:** Honour a w:br written straight under the paragraph ([73fa169](https://github.com/ChristopherVR/ooxml/commit/73fa16982ff5963a02cacbfeff4ad305bca4cde8))
- **docx:** Give a picture alone on its line the height of its font ([7247d61](https://github.com/ChristopherVR/ooxml/commit/7247d61366510fc20c6f9ce61fef9a361c1d2476))
- **docx:** Split a legacy table row without paragraph keep rules ([32628b5](https://github.com/ChristopherVR/ooxml/commit/32628b5f8238730610322bdd1802039e5979f8fc))
- **xlsx:** Print row heights at the device ratio of a measured default font ([9fb633d](https://github.com/ChristopherVR/ooxml/commit/9fb633d938655734e6259147fafc4fac5ca42827))
- **xlsx:** Print a sheet whose pageSetup omits paperSize on Letter ([e966c20](https://github.com/ChristopherVR/ooxml/commit/e966c20440b8693b432ef74743f49db007cffb61))
- **xlsx:** Print Arial 10 columns at the digit width Excel measures on its printer ([84dc64f](https://github.com/ChristopherVR/ooxml/commit/84dc64fd72d1c1ba14e26aa1f4a475085e0c471a))
- **docx:** Leave out the result of a field without a code ([f54a2c3](https://github.com/ChristopherVR/ooxml/commit/f54a2c392911a0a7964b6de3fc1beb671f56ec84))
- **opc:** Require the VBA entry lazily from CommonJS bundles ([e8075f7](https://github.com/ChristopherVR/ooxml/commit/e8075f7a628760992724ece331c846c7ff8c91f0))
- **opc:** Keep only trusted VBA projects runnable on every save ([0b3b989](https://github.com/ChristopherVR/ooxml/commit/0b3b9894f2cd409dd20bdb8f7208a361141169be))
- **opc:** Trust VBA only from the main part the product loaded ([e66d586](https://github.com/ChristopherVR/ooxml/commit/e66d5864509ad8be9e4ac60dab4ecc73ded45af5))
- **pptx:** Read VBA signs from parsed parts, never write a stray project ([2a95d4b](https://github.com/ChristopherVR/ooxml/commit/2a95d4b72aa88d43806d651a10eb089c308fe964))
- **xlsx:** Describe merged snapshots' VBA from the merged package ([e924b28](https://github.com/ChristopherVR/ooxml/commit/e924b287c4737a7d62fb38b64f3c769c1b5fd2e7))
- **opc:** Compare main types by case only, keep the loaded main part ([9e3bee5](https://github.com/ChristopherVR/ooxml/commit/9e3bee5f38093650a91d0a2b91a2c949147fddc4))
- **opc:** Drop a VBA type import the trust fix left unused ([8e7d4c0](https://github.com/ChristopherVR/ooxml/commit/8e7d4c0f308fc7e0ddf7834bb9032819f29075d8))
- **visio:** Make the history byte cap injectable and test it cheaply ([d5fa18a](https://github.com/ChristopherVR/ooxml/commit/d5fa18a5ef938889d0f32409f00d172084279c99))
- **xlsx:** Print a remeasured row at the device ratio of the default font ([9361326](https://github.com/ChristopherVR/ooxml/commit/936132630a7465ab01f01709825a2120b6d72720))
- **xlsx:** Fit printed numbers to their cell the way Excel does ([6a1ee10](https://github.com/ChristopherVR/ooxml/commit/6a1ee101c33ac68e4c1e63cd28f64868536ae8f5))
- **xlsx:** Repeat the fill character of a number format in the PDF export ([d41c4ef](https://github.com/ChristopherVR/ooxml/commit/d41c4ef15564f8643ffdb4a59b076a1579ee4002))
- **ci:** Close the open code scanning alerts and lint for their shapes ([d1c8bef](https://github.com/ChristopherVR/ooxml/commit/d1c8bef90b865324cc97f308b623dfe7addbe3f8))
- **xlsx:** Print Calibri 9, 10, 16 and Arial 8 columns at Excel's device digit width ([dec927e](https://github.com/ChristopherVR/ooxml/commit/dec927e51ef7c1a85ea717496a47b25ccb5f33f3))
- **docx,pptx:** Preserve figures and pictures in PDF exports ([c12b8d5](https://github.com/ChristopherVR/ooxml/commit/c12b8d57d965a2e39bea384703a2e5328ff74023))

### Performance

- Optimize XML traversal, startup bundles, and core/UI hot paths ([ea1d4f4](https://github.com/ChristopherVR/ooxml/commit/ea1d4f4cb319ae5383c7957a59437ee890220567))
- Parallelize PPTX load metadata reads and skip Word keystroke page-rect reflows ([40e6bf9](https://github.com/ChristopherVR/ooxml/commit/40e6bf9bbb50c17380e942ae98bf1feccf55e53e))
- **opc,xml,xlsx:** Native deflateRawSync, LiteElement read-only XLSX readers, and fast stripNonXml ([a04ae18](https://github.com/ChristopherVR/ooxml/commit/a04ae18f29eaed2ceefd8aa8494ee00b2c712dcd))
- **xlsx:** Avoid redundant sorts in forEachCell/write-cache and bound grid scroll overflow scan ([ec6fb01](https://github.com/ChristopherVR/ooxml/commit/ec6fb0164fcb6aa66db652a86942e5e2020d3b4d))
- **docx:** Parallelize header/footer/note reads and eliminate keystroke DOM scans in HeadingNavigator and PrintEditingIndex ([1d24ccb](https://github.com/ChristopherVR/ooxml/commit/1d24ccb5b3903783a10704b2e005fece1556b618))
- **pptx,diagram,suite:** Memoize chart view-models, fast SmartArt builtin decode, and Suite shell fixes ([e94f701](https://github.com/ChristopherVR/ooxml/commit/e94f7019c62992444cdf6e0fe3e6c2143199d946))
- **xlsx,ui:** Bring pdf-export and controls back within budget ([71ed638](https://github.com/ChristopherVR/ooxml/commit/71ed638554b28aa88699c1846e424d7b3d161b8b))
- **xlsx:** Keep the pivot engine out of the collaboration entry ([f28ce2c](https://github.com/ChristopherVR/ooxml/commit/f28ce2c1b92488f7ca569802d3f54e9fac6f7f01))
- **xlsx:** Load the package writer on the first save ([71e59ef](https://github.com/ChristopherVR/ooxml/commit/71e59ef5117d315580a8131de202184c02ef6e58))
- **automation:** Split the automation entry's ESM build ([1c5c220](https://github.com/ChristopherVR/ooxml/commit/1c5c220295326095412e845a070b0386b871cdb0))
- **docx:** Load formula table references and number pictures on update ([a1584c1](https://github.com/ChristopherVR/ooxml/commit/a1584c1a46284b089329085069fabd1c22a789e0))
- **opc:** Load the VBA inspection only for packages that show macros ([db716a2](https://github.com/ChristopherVR/ooxml/commit/db716a288c355c25022d51c739f6b8d4dc6b44d4))

### Refactor

- **docx:** Slim the property revision writers and readers ([8ca9fbe](https://github.com/ChristopherVR/ooxml/commit/8ca9fbe177525a70fa91f92c9ac6e596e1346694))
- **drawingml:** Share baked picture colour effects ([08c7114](https://github.com/ChristopherVR/ooxml/commit/08c7114fd9fced42b1d86134cfab0f77711cdd9c))
- **docx:** Write bookmark and comment markers through one path ([0c85b4d](https://github.com/ChristopherVR/ooxml/commit/0c85b4d0b985fe585e89b42ba90ed5df1fa66d44))
- **docx:** Give bookmarks and comments one edge rule table ([b7ea56f](https://github.com/ChristopherVR/ooxml/commit/b7ea56f7e2e8cfe265b56201c8aaedbc7fc3afd9))

### Documentation

- **docx:** Say what table and cell revision notices still lack ([f24cdb3](https://github.com/ChristopherVR/ooxml/commit/f24cdb34bfff7edbf46736db252314043aa1e75e))
- **docx:** Narrow the picture notices to what remains ([b591af1](https://github.com/ChristopherVR/ooxml/commit/b591af1f2bd6f8bcbe5fa284812441a18b2f38af))

### Testing

- **docx:** Fix punctuation in the justification regression ([2d30139](https://github.com/ChristopherVR/ooxml/commit/2d30139a25eadab13b841745480618327cbbb3f9))
- **xlsx:** Record the table style exports in the public surface ([72526fe](https://github.com/ChristopherVR/ooxml/commit/72526fe514938bb132cdb1738b6b72438e0d6548))
- **docx:** Record word's table cell theme fills in the tint corpus ([e9a9dc4](https://github.com/ChristopherVR/ooxml/commit/e9a9dc4a779d5f567562d07d7c9f7e4cb7c7d47d))
- **docx:** Run the picture specs in all six bindings ([bce2cd4](https://github.com/ChristopherVR/ooxml/commit/bce2cd43eee34be1092019a70278587acd024718))
- **docx:** Mark the intended em-dash in the word count cases ([4642a9e](https://github.com/ChristopherVR/ooxml/commit/4642a9e41ead1730bf07a7325d02801b5414fa15))
- **xlsx:** Compare the batched row fit with the current wrap rule ([52c8120](https://github.com/ChristopherVR/ooxml/commit/52c812011425bc0102a7547612d5a147112e8267))
- **opc:** Add VBA package cases to the security corpus ([1bdb0a2](https://github.com/ChristopherVR/ooxml/commit/1bdb0a2434548a1299b132780b0d2ddd51c5f143))
- **opc:** Add Word, PowerPoint and Visio VBA acceptance checks ([e4d2394](https://github.com/ChristopherVR/ooxml/commit/e4d2394b7175b730dd5da5ebef7c8cc63f77e8a9))
- **opc:** Show what the VBA trust fix closed in the security corpus ([033b24d](https://github.com/ChristopherVR/ooxml/commit/033b24d0508f22196673877404817fa4b573a05a))

## [2.12.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.12.0) - 2026-12-05

### Features

- **xlsx:** Add theme effects switching to page layout ([0959883](https://github.com/ChristopherVR/ooxml/commit/0959883fcedd49466291301e09c8665d5e26cfd5))
- **xlsx:** Print rich text runs and header pictures in pdf export ([24d8607](https://github.com/ChristopherVR/ooxml/commit/24d860766b965c616e6e62a3504842afe2e8e0cd))
- **xlsx:** Share filters, views, page setup, protection and pictures ([219c67f](https://github.com/ChristopherVR/ooxml/commit/219c67f8516b82978ef10d1346ed16130da58fea))
- **xlsx:** Edit pivot label, value and top 10 filters and formulas ([f5c3759](https://github.com/ChristopherVR/ooxml/commit/f5c37590ff6567ede277854eef740528ce1e7cfa))
- **xlsx:** Read excel binary workbooks on a lazy subpath ([96e33d7](https://github.com/ChristopherVR/ooxml/commit/96e33d7338fedcdc9e59cf29f38ad0fb0f066a2a))
- **xlsx:** Draw shape effects and fills and move form controls ([47ca7dc](https://github.com/ChristopherVR/ooxml/commit/47ca7dccfdef37e3f507b3b96878b68bedcde1b4))
- **xlsx:** Draw activex controls and keep extra sheet views ([e30f90f](https://github.com/ChristopherVR/ooxml/commit/e30f90fa9a163c8daa2cb45801cbafc42abe48c3))

### Bug Fixes

- **xlsx:** List closed features as supported in feature status ([c2139d1](https://github.com/ChristopherVR/ooxml/commit/c2139d15b57d8719198ff91cfcd13ee2d8c4a43c))
- **xlsx:** Match Excel for INFO memory keys and EUROCONVERT triangulation ([cb41a7a](https://github.com/ChristopherVR/ooxml/commit/cb41a7a242dd71434b3211360eb7be7968ea1db6))
- **xlsx:** Stop listing theme effects as missing ([7a4fb18](https://github.com/ChristopherVR/ooxml/commit/7a4fb1876e609cff4e5041a6cc601ac61f19ce9e))
- **xlsx:** Say when a picture inserted while shared stays local ([111af61](https://github.com/ChristopherVR/ooxml/commit/111af610c189aba949f7cc89edf25a1bc580b396))
- **docx:** Anchor a pdf logo when no column of text goes on beside it ([3107085](https://github.com/ChristopherVR/ooxml/commit/3107085a64ea3fc2ac247bace3f45292488c3085))
- **docx:** Float a pdf picture that runs past the bottom margin ([9664003](https://github.com/ChristopherVR/ooxml/commit/96640032fe49cf4604a763c15cdef30bd689f9b9))
- **docx:** Keep pdf pictures side by side instead of stacking them ([5065414](https://github.com/ChristopherVR/ooxml/commit/50654147fb8cc3493ba55cdd143851889b3f6ef9))
- **xlsx:** Keep characters xml cannot carry as excel's _xHHHH_ escapes ([eb7185f](https://github.com/ChristopherVR/ooxml/commit/eb7185f74e41ec9efd219f9a5ac824479cb9141d))
- **xlsx:** Sort by colour in the row order excel gives ([ba2bf40](https://github.com/ChristopherVR/ooxml/commit/ba2bf40074c3686b8d3db751205e9ff20ddb22e6))
- **docx:** Leave the room above a full pdf page to the flow ([b21ad5a](https://github.com/ChristopherVR/ooxml/commit/b21ad5ac24e985509de5ebcbed1b62b17ad6fb1f))

### Performance

- **pptx:** Cache metafile previews across deck loads ([b766e20](https://github.com/ChristopherVR/ooxml/commit/b766e207c8b746cb8058a31a579398a1756b365a))
- **xlsx:** Load the writer and snapshot merge on demand ([b86f85a](https://github.com/ChristopherVR/ooxml/commit/b86f85ac3e3b9d4503e1a8ee355343a8c2aab895))
- **xlsx:** Load the ods writer on the first save ([0f5fed1](https://github.com/ChristopherVR/ooxml/commit/0f5fed185b175da41d0781c6b3286f410f5e4813))

### Documentation

- **xlsx:** Close the pivot filter, formula and shared cache gap ([8437726](https://github.com/ChristopherVR/ooxml/commit/8437726efff0d258f04f501ddbf838f1d3c4624a))

### Testing

- **docx:** Keep prototype-named file names in the security corpus ([9c72037](https://github.com/ChristopherVR/ooxml/commit/9c720377fa841d7c93ab33e5a35151bce94bc91a))
- **xlsx:** Load the shape painters before checking gradient markup ([cf46aac](https://github.com/ChristopherVR/ooxml/commit/cf46aac57a1e5f10e7ce874b6258ebc6220013e7))

## [2.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.11.0) - 2026-12-05

### Features

- **xlsx:** Add locale and default paper size options to the PDF export ([75e32ef](https://github.com/ChristopherVR/ooxml/commit/75e32ef8c9f608f65c0832a5adac73c68cb0b2e4))
- **email:** Print HTML bodies with tables, boxes and styles ([79fd510](https://github.com/ChristopherVR/ooxml/commit/79fd510ef9259c948ffdd5b0e767a1f71aeaddc0))
- **xlsx:** Lay PivotTable value number formats onto the report ([c9a7378](https://github.com/ChristopherVR/ooxml/commit/c9a737868df063d400824f8b6001ca03f7aaf1b9))
- **xlsx:** Keep one zoom per sheet view and save it ([b365bfc](https://github.com/ChristopherVR/ooxml/commit/b365bfcd02997b1d23010a3f298113b0353cc92c))
- **xlsx:** Add review notes, accessibility pane, proofing and close ([f72a291](https://github.com/ChristopherVR/ooxml/commit/f72a291ff1a161b198492c9a21ca85c07aae60cb))
- **xlsx:** Group any drawings, nested, with Regroup and order ([5f01d65](https://github.com/ChristopherVR/ooxml/commit/5f01d655bc91a0c58736eec95cf262e89d666f81))
- **xlsx:** Add the docked PivotTable Fields pane ([1bf79ef](https://github.com/ChristopherVR/ooxml/commit/1bf79ef38cdc070a64d924b959c116f49e15dd6c))
- **xlsx:** Add @mentions to threaded comments through a host directory ([58e332e](https://github.com/ChristopherVR/ooxml/commit/58e332e02c94ded3b1f2c961800bea9b63a2b2d2))
- **xlsx:** Read and write OpenDocument spreadsheets on a lazy subpath ([0b03153](https://github.com/ChristopherVR/ooxml/commit/0b03153b2b282d7c75b5d09d9268522f14aba858))
- **ui:** Open and save OpenDocument spreadsheets in the Excel editor ([3dd5057](https://github.com/ChristopherVR/ooxml/commit/3dd5057116bda9c5f99302656aa3df5991003320))
- **xlsx:** Edit links, connections and refresh in the data model ([569837a](https://github.com/ChristopherVR/ooxml/commit/569837abb014d4993d8626650d2bbf172a1f9fa6))

### Bug Fixes

- **docx:** Fit wrapping floats below their anchors like Word ([c51da1f](https://github.com/ChristopherVR/ooxml/commit/c51da1f06cc7d08a22caa414f718c05b2e2a4fda))
- **docx:** Render embedded pictures inside drawing groups ([7b587f7](https://github.com/ChristopherVR/ooxml/commit/7b587f7c3c09934b8513ab9e4df566a6c19761b0))
- **chart:** Preserve Calc label kerning and authored chart strokes ([f453a83](https://github.com/ChristopherVR/ooxml/commit/f453a830e545c7c9f035f02933d8b6044052856f))
- **docx:** Rotate and flip pictures in Word PDF exports ([e0d483c](https://github.com/ChristopherVR/ooxml/commit/e0d483c205d8ec5d84b574d40780e438c363c582))
- **docx:** Scale quarter-turn group pictures on Word axes ([4202d63](https://github.com/ChristopherVR/ooxml/commit/4202d63d361313cd06a88b56f25232dbebeb1d46))
- **xlsx:** Use Calc rotated shape bounds for PDF text placement ([b29f6e8](https://github.com/ChristopherVR/ooxml/commit/b29f6e8e0f342ffe907844871b3bfbaef47a3500))
- **chart:** Match final Calc histogram and placeholder PDF labels ([24f3ae5](https://github.com/ChristopherVR/ooxml/commit/24f3ae5c3ae138fdc383a05f768274a007adee95))
- **docx:** Apply complex-script formatting to right-to-left runs ([cd19480](https://github.com/ChristopherVR/ooxml/commit/cd19480a5369580e81912258166e26ba3e532226))
- **docx:** Resolve complex-script theme fonts by language ([e3d7012](https://github.com/ChristopherVR/ooxml/commit/e3d7012774248864f7f953524de827d19abe8890))
- **docx:** Follow cross-script complex font theme references ([e20bf17](https://github.com/ChristopherVR/ooxml/commit/e20bf1742497f5ad4eb0bec0a53e0fd65f326fa9))
- **docx:** Reserve the font line for short inline drawings ([3506c5a](https://github.com/ChristopherVR/ooxml/commit/3506c5a42b6d02c697b49ed953edd6e876644cc9))
- **docx:** Match Word line spacing around inline drawings and text ([2bfc935](https://github.com/ChristopherVR/ooxml/commit/2bfc935ec43ddf98ce82da36217d56126a3f74bf))
- **docx:** Include vertical clearance when wrapping around drawings ([a319967](https://github.com/ChristopherVR/ooxml/commit/a3199672bb263d630e17f136735161616a3da1ad))
- **docx:** Respect numbering restarts at odd and even sections ([7797177](https://github.com/ChristopherVR/ooxml/commit/7797177e464699e0619925102929824575d499d1))
- **docx:** Preserve PDF text spaces beside tab leaders ([9016bab](https://github.com/ChristopherVR/ooxml/commit/9016bab45b1a1e255390ffd0e4d33cc01b97243b))
- **docx:** Retain consecutive authored spaces in PDF text ([4f81dc4](https://github.com/ChristopherVR/ooxml/commit/4f81dc48c9be13d705e7e8a3bbd737ba45de91b3))
- **docx:** Fit single-column automatic tables to the text column ([260c1f9](https://github.com/ChristopherVR/ooxml/commit/260c1f956ec3c5af30e460a56f3afad43f3c3cad))
- **docx:** Preserve PDF spaces after list tabs ([473db11](https://github.com/ChristopherVR/ooxml/commit/473db11c0db5c748b52ccf3d1b659053808f9829))
- **docx:** Draw underscore glyphs for line tab leaders ([4938409](https://github.com/ChristopherVR/ooxml/commit/4938409f1bc8143e7b179c2a5f9a4f24f0386f52))
- **docx:** Preserve positioned spaces on blank PDF lines ([49d7466](https://github.com/ChristopherVR/ooxml/commit/49d74669bd72ea4b1274e8f3c6bb52489a848646))
- **docx:** Match Word line metrics for legacy East Asian fonts ([cea4c02](https://github.com/ChristopherVR/ooxml/commit/cea4c0251f07c7b0a62bb3d7be8caf260f84332e))
- **docx:** Wrap header text below page-top pictures ([d8dce30](https://github.com/ChristopherVR/ooxml/commit/d8dce3088070875d6feded2748ed6aa555a38e48))
- **docx:** Use Devanagari fallback metrics in browser layout ([dd4a5e4](https://github.com/ChristopherVR/ooxml/commit/dd4a5e4da2abeb31f83b6e56699e620ec098e4fe))
- **docx:** Shape Devanagari text in PDF exports ([d59d573](https://github.com/ChristopherVR/ooxml/commit/d59d573cec8d72fdf71c64e095207dbb5df2828a))
- **docx:** Preserve and resample indexed pictures in PDF exports ([53cba1e](https://github.com/ChristopherVR/ooxml/commit/53cba1e1da5cfde8c799392c65a7591c645abed0))
- **docx:** Render grayscale and black-and-white pictures in PDFs ([61acec8](https://github.com/ChristopherVR/ooxml/commit/61acec830e7c94eb1f2286dcb660ee9de0f80b7d))
- **docx:** Fit pictures to whole-twip print frames ([135cf72](https://github.com/ChristopherVR/ooxml/commit/135cf725c02f06e0634efc5efcc11f48a9e50d91))
- **docx:** Align borderless floating tables like Word ([7549d2d](https://github.com/ChristopherVR/ooxml/commit/7549d2d87408c5de674ecf10c072fdde3be0f135))
- **docx:** Use the first row to align floating tables ([aebdd12](https://github.com/ChristopherVR/ooxml/commit/aebdd1245d6b1857579eb0b71773b6f22115e6fb))
- **docx:** Follow uneven table rows with outside borders ([fc0b764](https://github.com/ChristopherVR/ooxml/commit/fc0b764316dc3f75781d8c7b2edeb3956352411f))
- **docx:** Keep PDF glyph advances across font faces ([4e7bcfb](https://github.com/ChristopherVR/ooxml/commit/4e7bcfb00cb412b6d6bd262ec48d2308c28f6ff0))
- **docx:** Round PDF column origins and left indents separately ([5afd01e](https://github.com/ChristopherVR/ooxml/commit/5afd01e36e5d469e79f9e7ed22a5f8a428181e8d))
- **docx:** Match Word text origins in legacy centered tables ([93cac85](https://github.com/ChristopherVR/ooxml/commit/93cac850cb34f659ef4806b0b472b66bdc4e4ecc))
- **docx:** Paginate merged table cells alongside neighboring rows ([221a01d](https://github.com/ChristopherVR/ooxml/commit/221a01db104991ffef3e3db2756e2f00932e1308))
- **docx:** Preserve a single leading space in PDF text ([51ba905](https://github.com/ChristopherVR/ooxml/commit/51ba9050090793970ec7d6b93778f205f10f2d9e))
- **docx:** Snap centered floating table borders from the frame ([c396fe6](https://github.com/ChristopherVR/ooxml/commit/c396fe65922d12cb2b2a7a202fe41821f9b992fd))
- **docx:** Fit PDF table shading inside solid borders ([5c5581b](https://github.com/ChristopherVR/ooxml/commit/5c5581b0f6cb2d326f8b3047f03408325d426d09))
- **docx:** Project both edges of the PDF table bottom rule ([da6bb8c](https://github.com/ChristopherVR/ooxml/commit/da6bb8c7bb48ef88503e9be9e907408496e180af))
- **docx:** Round PDF text baselines to Word's coordinate precision ([73db15c](https://github.com/ChristopherVR/ooxml/commit/73db15c4c643ae68a9000226689b3700fc942dd4))
- **docx:** Preserve selectable spaces for plain PDF tabs ([3e8b60f](https://github.com/ChristopherVR/ooxml/commit/3e8b60f4862b3fcaa3779dcae93ecc8cf6d241cb))
- **docx:** Keep hanging text visible in text box insets ([f621d80](https://github.com/ChristopherVR/ooxml/commit/f621d80fa73aab4a5f4b1e99d3dcd102bcadb72e))
- **docx:** Reserve themed outline width inside text boxes ([e62be1a](https://github.com/ChristopherVR/ooxml/commit/e62be1a6809cb092cc0256417eb9f444afe4e5d8))
- **docx:** Size fully merged rows from Word's default mark ([db4603d](https://github.com/ChristopherVR/ooxml/commit/db4603da6fff3747dc3732afe0529348d84b3edd))
- **docx:** Round justified PDF space advances separately ([672b95c](https://github.com/ChristopherVR/ooxml/commit/672b95c08040f1ef4558a1c2264232a5c8e70961))
- **docx:** Place PDF paragraph bottom rules on the Word grid ([de1147f](https://github.com/ChristopherVR/ooxml/commit/de1147f1443c3e6c021384e30540c3f079eda896))
- **docx:** Align positional tabs to Word's printer columns ([fb6aaf0](https://github.com/ChristopherVR/ooxml/commit/fb6aaf0772843891bac66cbb2cd9d88eb0e85c4c))
- **docx:** Reconcile local and upstream Word layout ([bd874f2](https://github.com/ChristopherVR/ooxml/commit/bd874f2cc6504f4197e326c398abcd84f8e85a8b))
- **docx:** Improve Word layout and PDF export fidelity ([36690d4](https://github.com/ChristopherVR/ooxml/commit/36690d450f37538900b179092ee2ca05089b09b3))
- **docx:** Paginate merged floating tables like Word ([03b5fc1](https://github.com/ChristopherVR/ooxml/commit/03b5fc1a107eb223d947c1088a559b720f06396c))
- **docx:** Render grouped charts and match Word section breaks ([6af66e1](https://github.com/ChristopherVR/ooxml/commit/6af66e1d8478867c2c9f3866c03e01849a80a4a8))
- **docx:** Match native Word text and PDF rendering ([f419dc3](https://github.com/ChristopherVR/ooxml/commit/f419dc38af9aedfc050727fdc855e62800507ea2))
- **docx:** Improve native Word layout and PDF fidelity ([106cd27](https://github.com/ChristopherVR/ooxml/commit/106cd27ed74623b8b4f5a865336e70b60221a37c))
- **chart:** Wrap and clip outside pie labels in Word export ([5a9c360](https://github.com/ChristopherVR/ooxml/commit/5a9c3609fc79bf32141583705890b1af5c6ac6d8))
- **docx:** Keep opening marks in continuous sections ([db6671f](https://github.com/ChristopherVR/ooxml/commit/db6671f60fabcd4e920359d495f54e6b10f1097b))
- **docx:** Preserve PDF reading order across wrapped lines ([bb6ba0a](https://github.com/ChristopherVR/ooxml/commit/bb6ba0aa8349d3bd3e62787344d9a8e4e651e377))
- **docx:** Render flat 3-D text effects in PDFs ([0e53896](https://github.com/ChristopherVR/ooxml/commit/0e538968897cf086a82739113ff72abcb64856cc))
- **docx:** Refresh page references when exporting PDFs ([cbfc44f](https://github.com/ChristopherVR/ooxml/commit/cbfc44f54642df7c1c92c55d4d462ce844da45d4))
- **docx:** Match Word font weight for bookmark field errors ([32bb7c2](https://github.com/ChristopherVR/ooxml/commit/32bb7c26880455c0fc22de3d0b4deae01cce1a61))
- **docx:** Preserve Word paper geometry for fractional twips ([2964963](https://github.com/ChristopherVR/ooxml/commit/296496300e252efd29154ba0bfb56fc1e8447e8e))
- **docx:** Align dot leaders after plain tab stops ([1e5a764](https://github.com/ChristopherVR/ooxml/commit/1e5a76486ca9183e8d1c4993a532b7eef3961941))
- **docx:** Honor VML text box width and vertical anchors ([ee82f25](https://github.com/ChristopherVR/ooxml/commit/ee82f257de9468ffb01e23239b0d2fe871751373))
- **docx:** Use the anchor section grid in text boxes ([5503897](https://github.com/ChristopherVR/ooxml/commit/55038979a1ba70248e4d0e0f1d968f33fbba7ecf))
- **docx:** Position text against resized shape geometry ([0bfec2e](https://github.com/ChristopherVR/ooxml/commit/0bfec2e39d80555244f6e7ac5dfeadb860c743a0))
- **docx:** Match legacy PDF kerning and VML contours ([8b588d9](https://github.com/ChristopherVR/ooxml/commit/8b588d98aeb8a26fe088e6c25fadfb6b282f14a9))
- **docx:** Match Word text flow across column sections ([19caa0b](https://github.com/ChristopherVR/ooxml/commit/19caa0b8bff0131d83dfe9ab183ba677c4eb55bf))
- **docx:** Retain small PDF glyph positioning errors ([0f3d557](https://github.com/ChristopherVR/ooxml/commit/0f3d55783376fc0ecf17baf8dd07acd694010fad))
- **docx:** Render grouped VML freeforms in PDFs ([b8a1c74](https://github.com/ChristopherVR/ooxml/commit/b8a1c7425561a41e78b601eb91c94c30c7c8d966))
- **docx:** Round right-aligned PDF text from the page edge ([8155d33](https://github.com/ChristopherVR/ooxml/commit/8155d33dfdbd55aceab95d0620568d35db271088))
- **docx:** Match Word PDF chart color precision ([632a357](https://github.com/ChristopherVR/ooxml/commit/632a3572a2d1114853fb50d4d146c26fd43ac7b6))
- **chart:** Match Word date-axis plot margins ([c8eb806](https://github.com/ChristopherVR/ooxml/commit/c8eb80632b1451e306f4ed5537ef88c45d2a3595))
- **docx:** Match Word PDF compression for opaque photos ([e45cbf6](https://github.com/ChristopherVR/ooxml/commit/e45cbf6f95a6cc8e65a36e80e7dcb4506141b575))
- **docx:** Use font line spacing below inline pictures ([e35462e](https://github.com/ChristopherVR/ooxml/commit/e35462e50bae364acab37afbdadf964cfb3f2ae0))
- **docx:** Match Word PDF text matrix boundaries ([60409d8](https://github.com/ChristopherVR/ooxml/commit/60409d8a7f77f51ac3285c2235ef0e2259fd8887))
- **docx:** Snap page-anchored frame text to Word PDF columns ([3af0ca3](https://github.com/ChristopherVR/ooxml/commit/3af0ca36a3133861437dc6e6a1070cbd85c83ef3))
- **docx:** Align PDF text matrices after numbering tabs ([a2fe29e](https://github.com/ChristopherVR/ooxml/commit/a2fe29e39d5c6a3e9c03a8f36ad5f7c6838797d5))
- **docx:** Scale complete Word PDF glyph chunks ([f3838c9](https://github.com/ChristopherVR/ooxml/commit/f3838c9efafad1e2b740006332ab5ee9d3ea14fe))
- **docx:** Recompress standard PDF JPEGs like Word ([21c68de](https://github.com/ChristopherVR/ooxml/commit/21c68de3d7c55cb33bbe34980c7fc93d56d85492))
- **docx:** Place facing-page drawing anchors by displayed page ([3925811](https://github.com/ChristopherVR/ooxml/commit/3925811f940ab34a211f44c49ff4bc0a7b0f92d3))
- **docx:** Align anchored drawing effect extents ([4b14709](https://github.com/ChristopherVR/ooxml/commit/4b14709209505a9418aa44e6d5b1172aa85dce5f))
- **docx:** Estimate full and half em East Asian advances ([e2d3666](https://github.com/ChristopherVR/ooxml/commit/e2d3666f6c9e25b9189e62683c7631c5f7a60586))
- **docx:** Fit PDF bitmap matrices and preserve VML crops ([c1c9048](https://github.com/ChristopherVR/ooxml/commit/c1c9048aa6e948a4e705af52b08b94441d3c2b68))
- **docx:** Match Word PDF bitmap downsampling ([49e4c16](https://github.com/ChristopherVR/ooxml/commit/49e4c16fb274fc87ab2c72651c9065d4294fa245))
- **docx:** Retain Word PDF text origins below half-column ties ([fb23f33](https://github.com/ChristopherVR/ooxml/commit/fb23f33997421af885577a69f1157569dce5eab1))
- **docx:** Scale descent below single line spacing ([773eca8](https://github.com/ChristopherVR/ooxml/commit/773eca889c11a061e34b7720a2769aeb9b803bd5))
- **docx:** Scale PDF font sizes through the page device height ([b2bef34](https://github.com/ChristopherVR/ooxml/commit/b2bef34f3e05aebfd9b7dcea1591140e28620340))
- **docx:** Align VML groups to their hairline outline bounds ([f7553ee](https://github.com/ChristopherVR/ooxml/commit/f7553ee046297ea1152a51405597dda58c3fc6a5))
- **docx:** Use estimated font metrics in fontless PDF exports ([3036911](https://github.com/ChristopherVR/ooxml/commit/3036911464c3af7bc57532df169f7cde96bca55c))
- **docx:** Interpolate JPEG pictures in PDF exports ([e50d35d](https://github.com/ChristopherVR/ooxml/commit/e50d35d2ce87a8af70766187438761c9da0d0a58))
- **docx:** Reserve top border space in table rows ([7677c22](https://github.com/ChristopherVR/ooxml/commit/7677c22340bf9b6390e94855b1c30bec66a19770))
- **docx:** Place DrawingML offsets in whole twips ([c418e69](https://github.com/ChristopherVR/ooxml/commit/c418e6916bd1d3bd7ee7ea9c6c8f90a7a51a9933))
- **docx:** Match themed outlines and mixed drawing anchors ([2498084](https://github.com/ChristopherVR/ooxml/commit/24980841e2abc1dcbc3d74485bde25e81305c9e7))
- **docx:** Resolve floating drawing sizes from page geometry ([c76b803](https://github.com/ChristopherVR/ooxml/commit/c76b803c8c19fdb3be9cd76fa40870eb40e9695a))
- **docx:** Paint inherited drawing outline joins ([e178032](https://github.com/ChristopherVR/ooxml/commit/e1780328c512c74662ad3cf22389ddad50afdd02))
- **docx:** Match Word PDF coordinates for grouped rectangles ([7addbb1](https://github.com/ChristopherVR/ooxml/commit/7addbb1e1ac79b268e018e9ed305e6f2f88096c7))
- **docx:** Place grouped text boxes on the PDF page grid ([538fe61](https://github.com/ChristopherVR/ooxml/commit/538fe615fc9716ff01b6d4900e9ebad966b6ca3d))
- **docx:** Match Word PDF glyph width rounding ([fcaa063](https://github.com/ChristopherVR/ooxml/commit/fcaa063c7b10e43a6e0f45846674f3dcd5da2b6f))
- **docx:** Match right-to-left text placement on the PDF grid ([f0cfabc](https://github.com/ChristopherVR/ooxml/commit/f0cfabc272602bc4c5556094dac966afb87ce58a))
- **docx:** Preserve the precision of theme tint and shade bytes ([45891d3](https://github.com/ChristopherVR/ooxml/commit/45891d3784e9f5b63846eddd04813db91353f32c))
- **docx:** Position non-wrapping siblings at shared anchors ([d8dd8be](https://github.com/ChristopherVR/ooxml/commit/d8dd8be649521ef308035f212e9201bf8bb11826))
- **docx:** Paint standalone rectangles at Word PDF extents ([3544120](https://github.com/ChristopherVR/ooxml/commit/3544120b0bc387ea4cac0e74c53a46db85fef5f0))
- **docx:** Align standalone text boxes to the Word PDF grid ([dc1a4f7](https://github.com/ChristopherVR/ooxml/commit/dc1a4f7b6cb9944774c6a65937a854092c82acae))
- **docx:** Honor Word printer half-row baseline ties ([5878106](https://github.com/ChristopherVR/ooxml/commit/5878106775b5390beff0038ad21acf466a3bede0))
- **docx:** Paint solid body-table borders on the Word PDF grid ([0e6d58a](https://github.com/ChristopherVR/ooxml/commit/0e6d58ae2f94066d5f426e50bd4abaef46c8a1f2))
- **docx:** Match Word PDF table rail endpoints and padding ([d2bd6a7](https://github.com/ChristopherVR/ooxml/commit/d2bd6a732753ee39e0efc2b805d5aefb7a031ab5))
- **docx:** Paint paragraph shading at Word PDF bounds ([a2fdfcc](https://github.com/ChristopherVR/ooxml/commit/a2fdfcccc08d7b2e0805f4fed7cf40d949a7ecb3))
- **docx:** Export section column separators to PDF ([b0d9027](https://github.com/ChristopherVR/ooxml/commit/b0d90277b8a9487dad2170a6236da64fcb058551))
- **docx:** Preserve Word PDF table border extent precision ([41ff74d](https://github.com/ChristopherVR/ooxml/commit/41ff74d2e538703df40a12fcc043eac3531f0e96))
- **docx:** Reserve Word PDF column chart plot margins ([1c0cd52](https://github.com/ChristopherVR/ooxml/commit/1c0cd522d363c2a31b7f2a66dffe10265a43a2d8))
- **chart:** Paint authored bar and column series outlines ([f5f9c19](https://github.com/ChristopherVR/ooxml/commit/f5f9c196a58d48d88bb84f1abdcb6a9278e39d15))
- **docx:** Match Word PDF text colors and printed form fields ([473f1d8](https://github.com/ChristopherVR/ooxml/commit/473f1d886f563494aa006b0a64483fd6c09db9f9))
- **docx:** Preserve Word leading for legacy East Asian fonts ([0e097d2](https://github.com/ChristopherVR/ooxml/commit/0e097d2381a43ac4d65a1addf7430f360ce268a8))
- **docx:** Match Word PDF paragraph bottom rules ([d01f8c9](https://github.com/ChristopherVR/ooxml/commit/d01f8c918ac0d4021f32db8cf389232d308a0dd3))
- **docx:** Match Word text frame sizing, wrapping and shading ([f7f27f3](https://github.com/ChristopherVR/ooxml/commit/f7f27f3d857dab7afa0f59cc31a46507c33484cd))
- **docx:** Match Word PDF borders around paragraph frames ([057b84b](https://github.com/ChristopherVR/ooxml/commit/057b84bced8b773a34c9d3f1537d6da577cf8a87))
- **docx:** Preserve PDF spacing with occasional glyph corrections ([39ded2b](https://github.com/ChristopherVR/ooxml/commit/39ded2b21ee11f71c8cd855b86cebbedecb17786))
- **docx:** Keep tracked text boundaries in clean PDF exports ([889b18d](https://github.com/ChristopherVR/ooxml/commit/889b18d626e5e8a3fe03b53ae493513524576538))
- **docx:** Align PDF run backgrounds to the Word device grid ([a286baa](https://github.com/ChristopherVR/ooxml/commit/a286baaca7ee5b660694b269f0cc5af3c90c3a50))
- **docx:** Preserve kerned line advances and table text origins in PDF ([f9c369e](https://github.com/ChristopherVR/ooxml/commit/f9c369eb61d870429ff423724aa6bf0bdf49ee42))
- **docx:** Reflow footers around bottom-margin drawings ([6a4cd05](https://github.com/ChristopherVR/ooxml/commit/6a4cd05775c83c5e5dfc8e33dd09f0411311e6b9))
- **docx:** Tile short-dash table top borders in PDF ([8b522fb](https://github.com/ChristopherVR/ooxml/commit/8b522fb99b1f7548e1de16926920505b316f7c1c))
- **docx:** Tile short-dash table right borders in PDF ([f6f9e27](https://github.com/ChristopherVR/ooxml/commit/f6f9e279969e7bf09bad87d483c12ae4f762317b))
- **docx:** Align centered PDF text to Word's printer grid ([57a5898](https://github.com/ChristopherVR/ooxml/commit/57a58980a071defa32e3611a19d120076eaad939))
- **docx:** Match Word's byte-scale theme tint interpolation ([50fa904](https://github.com/ChristopherVR/ooxml/commit/50fa90419ea4f7c861ca31082d0df3143467eef3))
- **docx:** Align floating table frames and paint their PDF rules ([282da24](https://github.com/ChristopherVR/ooxml/commit/282da24800d09b715583e5b7f24b99a890eecdc2))
- **docx:** Write Word PDF neutral paint in DeviceGray ([684ea44](https://github.com/ChristopherVR/ooxml/commit/684ea443fb820978de1bcc15091fc9ee004b029d))
- **docx:** Reset Word PDF text matrices around standalone dashes ([409b384](https://github.com/ChristopherVR/ooxml/commit/409b384679ea0e74309c2932db90987df862097a))
- **docx:** Restart PDF text matrices at authored dashes ([a4ac3fd](https://github.com/ChristopherVR/ooxml/commit/a4ac3fd3833a64c450b49d156dcdabe4ab636bbe))
- **docx:** Round left PDF indents from the paragraph column ([bdec7cb](https://github.com/ChristopherVR/ooxml/commit/bdec7cb4a81fb285076924627a05dd81da72fa83))
- **chart:** Reserve bottom axis titles in automatic Word plots ([71df507](https://github.com/ChristopherVR/ooxml/commit/71df507dd9fda0d06b57976e8622a150c9ec9f1a))
- **docx:** Align inline PDF table shading inside solid rules ([edb6226](https://github.com/ChristopherVR/ooxml/commit/edb6226293f76f27019ae2b7c02aaf82c4c21b56))
- **docx:** Match Word PDF table line shading and paint order ([9ed23aa](https://github.com/ChristopherVR/ooxml/commit/9ed23aaa2d36c7a9442b01faab2b192b2b6a474a))
- **docx:** Match Word PDF picture rotation and soft masks ([cb911e4](https://github.com/ChristopherVR/ooxml/commit/cb911e469e11e133e344548ffff0d8b5b5e93a92))
- **docx:** Paint DrawingML locked canvas groups ([7a6394b](https://github.com/ChristopherVR/ooxml/commit/7a6394b353876b820afafedca3759b1348ca6d1d))
- **docx:** Snap isolated PDF top borders to the printer grid ([2138fc5](https://github.com/ChristopherVR/ooxml/commit/2138fc5dafd348bba3f3959da54e9de6ecbc8865))
- **docx:** Preserve Word PDF RGB channel precision ([a6872bd](https://github.com/ChristopherVR/ooxml/commit/a6872bd2580aa81a696bbcef11a7dd4320513f90))
- **docx:** Match Word PDF character highlight edges and spacing ([6f54c61](https://github.com/ChristopherVR/ooxml/commit/6f54c61de391463a7ee131bb9b52662b48c3b88e))
- **docx:** Crop inline bitmaps on the Word PDF grid ([e186a5c](https://github.com/ChristopherVR/ooxml/commit/e186a5c16e782187a5074297a86bba81dccb5fb7))
- **docx:** Match Calibri fractional printer advances ([f22be34](https://github.com/ChristopherVR/ooxml/commit/f22be34cf0c96b5fcc56898a1b2ab4a5090c1c0a))
- **docx:** Align PDF advance chunks and tabbed text ([0adef69](https://github.com/ChristopherVR/ooxml/commit/0adef69afe7d86f72e322d715c671fdf1a14930e))
- **docx:** Inherit theme font slots and keep opening section marks ([dfe5fda](https://github.com/ChristopherVR/ooxml/commit/dfe5fda3b7b2a9317f2d7b1bcd0d97b4ab0b3c56))
- **docx:** Position table row groups in their paragraph frames ([041aa9a](https://github.com/ChristopherVR/ooxml/commit/041aa9a571ca6e933f0da4f358f3fa1e9267570e))
- **docx:** Center wrapped paragraph tails on the Word PDF grid ([df2c45b](https://github.com/ChristopherVR/ooxml/commit/df2c45bc64643a0380a05078073041b4ba45ce2c))
- **docx:** Draw editable-range brackets in Word PDFs ([226bb2b](https://github.com/ChristopherVR/ooxml/commit/226bb2ba5269326e4ee8f815f7007ebf44184bd0))
- **docx:** Align dotted PDF leader batches to the device grid ([60a16e7](https://github.com/ChristopherVR/ooxml/commit/60a16e7cbebfdc5ef7e01b1829705ae5af8f7a28))
- **docx:** Fit nested floating tables to their cell edges ([e2e463c](https://github.com/ChristopherVR/ooxml/commit/e2e463cd9dd887a905fe1c90bef63c26ad09e578))
- **docx:** Round Aptos PDF advances by compatibility mode ([f42ce33](https://github.com/ChristopherVR/ooxml/commit/f42ce3362723cd2c68d3c5a98e2adf0bc822d85a))
- **docx:** Round PDF justification separately from space glyphs ([f5b6fc5](https://github.com/ChristopherVR/ooxml/commit/f5b6fc50398be2a9225417de4e06f433b8b903cd))
- **docx:** Match legacy glyph rounding and implicit Normal defaults ([5ed2873](https://github.com/ChristopherVR/ooxml/commit/5ed2873e3a63b1c5f2205431f48742f54e42ec24))
- **docx:** Shape OpenType ligatures in PDF export ([8937bd1](https://github.com/ChristopherVR/ooxml/commit/8937bd1176d54f674f711d85c24944eea8cc5fd6))
- **docx:** Align PDF line numbers on the printer grid ([0151cdc](https://github.com/ChristopherVR/ooxml/commit/0151cdc244857a72d2130c6d540bb4e006f60130))
- **docx:** Round kerned Calibri PDF advances together ([974323b](https://github.com/ChristopherVR/ooxml/commit/974323b77d8a9cc392134176823450df8ca76ebc))
- **docx:** Align paragraph side borders with Word PDF ([f30b55e](https://github.com/ChristopherVR/ooxml/commit/f30b55e9b2eba51c358583d2112dc54ef0ef9a18))
- **docx:** Resolve bidirectional paragraph indents ([ca5feb8](https://github.com/ChristopherVR/ooxml/commit/ca5feb8c9d201a1906bcea95b36ef160efe2afb7))
- **docx:** Resolve right-to-left paragraph alignment ([e8f024f](https://github.com/ChristopherVR/ooxml/commit/e8f024fc919729d032ae5bddfdcfafe0747a5695))
- **docx:** Draw footnote rules at Word’s font metrics ([22bc322](https://github.com/ChristopherVR/ooxml/commit/22bc322be0016d2a596dd5a0a299b235bf7145ea))
- **docx:** Round scripted font sizes to half points ([d83f06c](https://github.com/ChristopherVR/ooxml/commit/d83f06cb16fb19f32eca797e666aaae81b2ec0a1))
- **docx:** Snap justified text indents to the printer grid ([a220c58](https://github.com/ChristopherVR/ooxml/commit/a220c586c553fa2cee3916486ebce529042c7ce8))
- **docx:** Match Word positional tab alignment ([5692331](https://github.com/ChristopherVR/ooxml/commit/5692331a293806db913cdae6fbd475ab6db40436))
- **docx:** Match Word PDF rules below empty paragraphs ([a2330ce](https://github.com/ChristopherVR/ooxml/commit/a2330ce3e2c6330c961f401531476d726c78d7c5))
- **docx:** Keep printer advances across justified font faces ([0044c5d](https://github.com/ChristopherVR/ooxml/commit/0044c5df94447abce2ea250959619da497526193))
- **docx:** Apply the paragraph side-border outset once ([08e9201](https://github.com/ChristopherVR/ooxml/commit/08e9201245971268057c91cec657fe27841cf310))
- **docx:** Keep revision session IDs with the original run ([0d7f3c2](https://github.com/ChristopherVR/ooxml/commit/0d7f3c2b05c19f40c8aefe3089d3b32bbf8b0691))
- **docx:** Use frame bounds for anchored paragraph borders ([26c16c5](https://github.com/ChristopherVR/ooxml/commit/26c16c5e44bdead909ee6a1b4d3cd05dbca84abd))
- **docx:** Restore Word font selection and full-width spaces ([1b6e6ca](https://github.com/ChristopherVR/ooxml/commit/1b6e6cad7837085bc7401528bf8a1a9fcb4734d5))
- **docx:** Use Word facing-page margins for relative heights ([6292338](https://github.com/ChristopherVR/ooxml/commit/629233879b07c25976c4d7947693d2c731e4f9c9))
- **docx:** Reserve partial row borders in body tables ([4a4b962](https://github.com/ChristopherVR/ooxml/commit/4a4b9622e8eb592022b93563fa830704e4289bdc))
- **docx:** Keep legacy split marks at next-page sections ([cfe145e](https://github.com/ChristopherVR/ooxml/commit/cfe145e84d31addb7957473751b15eb87771c621))
- **docx:** Retain Word floating table overhang and offset ([b6eb6c9](https://github.com/ChristopherVR/ooxml/commit/b6eb6c971483dc7767aa6a614c93af385c10556f))
- **docx:** Match Word paragraph shading and frame wrap edges ([300b2f2](https://github.com/ChristopherVR/ooxml/commit/300b2f211ca107680648b9e88ae2ec3cf1b7a95a))
- **docx:** Preserve text-anchored floating table positions ([029180f](https://github.com/ChristopherVR/ooxml/commit/029180f8fb4bb7fbf2d34ec519c82ce4d33fb8d5))
- **docx:** Resolve Word text origin ties at half columns ([1d49507](https://github.com/ChristopherVR/ooxml/commit/1d495079df6ac6dff63f1f18fb0ba41470eb0405))
- **docx:** Restore Word nested and offset table border grids ([6270256](https://github.com/ChristopherVR/ooxml/commit/6270256b621b77180e6d8c701219f25ccde88057))
- **xlsx:** Restore Calc PDF chart and drawing placement ([e46d3e2](https://github.com/ChristopherVR/ooxml/commit/e46d3e2dab68ccb63ad203d541302705af9521eb))
- **docx:** Carry Word glyph advances across text boundaries ([5ce7a72](https://github.com/ChristopherVR/ooxml/commit/5ce7a7207e5aeb19d9e497b22576ec74dfea0786))
- **docx:** Preserve legacy alignment around forgotten tabs ([220ef6f](https://github.com/ChristopherVR/ooxml/commit/220ef6f67ba6b0343a3ef3b1bbc57f6d8f5e85b9))
- **docx:** Retain floating table anchors and inline drawing origins ([c34efa5](https://github.com/ChristopherVR/ooxml/commit/c34efa5d4e6c30d9f8ab8135699b7e9c66a20aae))
- **docx:** Preserve breaks after tables and VML text insets ([37347e5](https://github.com/ChristopherVR/ooxml/commit/37347e5d1eeeed7a9c3079d9934a9372c8ab1820))
- **pdf:** Export the shared drawing painters and clear lint errors ([e421916](https://github.com/ChristopherVR/ooxml/commit/e4219168d787eea82d94f961b34988c51721b816))
- **xlsx:** Restore Calc PDF chart and drawing placement ([b5429ef](https://github.com/ChristopherVR/ooxml/commit/b5429efbf9fd9db6bb2761d1774f545d9a39e2d8))
- **docx:** Write no-break spaces where the pdf shows them ([5656042](https://github.com/ChristopherVR/ooxml/commit/56560424cbe775c8c67acf7325603c86b018b6e0))
- **docx:** Start each pdf column at its own height ([4288287](https://github.com/ChristopherVR/ooxml/commit/428828734e8fc6e6c85beaf127b46399fd437df7))
- **docx:** Keep kerned pdf lines from reading as justified ([6058f6c](https://github.com/ChristopherVR/ooxml/commit/6058f6c6f4e5c61b4a7434fc2c6cfc58a026e1c3))
- **docx:** Keep tabs past the right margin and justified lines like word ([1fd6cda](https://github.com/ChristopherVR/ooxml/commit/1fd6cda2d4522360e854fbf6af3117f57579d9b6))
- **docx:** Bound tabs past the margin and keep tab-only lines aligned ([639934c](https://github.com/ChristopherVR/ooxml/commit/639934c395b682e3fa833274b6bcb134244acba0))
- **xlsx:** Print wrapped automatic rows at Excel's 14.52 pt line height ([be1437e](https://github.com/ChristopherVR/ooxml/commit/be1437ed8b74e72e134acc31e69e9d5ee4d97198))
- **docx:** Keep pdf paragraphs whole and read typed list labels ([4cf383e](https://github.com/ChristopherVR/ooxml/commit/4cf383e0dcaf259babcb856bce255265010da926))
- **docx:** Keep pdf pages, feet and pictures where word put them ([ba6dd95](https://github.com/ChristopherVR/ooxml/commit/ba6dd95cc5a2426afb1eaec52b66e02dd09c06e6))
- **docx:** Keep pdf import test helpers out of the package ([d04ccb1](https://github.com/ChristopherVR/ooxml/commit/d04ccb1067361457899413c953a15933c5c559c0))
- **docx:** Keep pdf footer logos and column pictures in place ([fed8f94](https://github.com/ChristopherVR/ooxml/commit/fed8f947e526f8348c5416e3e6f9a320b7a55afd))
- **docx:** Draw Draft view paragraph border groups as one box ([da95134](https://github.com/ChristopherVR/ooxml/commit/da95134d7cc0296c5bf8e429d56cd75a755190a4))
- **docx:** Read clipboard style sheets in linear time ([6b82474](https://github.com/ChristopherVR/ooxml/commit/6b82474c035e358b2f44578ca5a5ccb160630264))
- **email:** Match a mail style sheet once per kind of element ([e3c9b96](https://github.com/ChristopherVR/ooxml/commit/e3c9b963644958a2f55291b6b51c1622d5dd1551))
- **email:** Keep an exported HTML body below its header ([631c083](https://github.com/ChristopherVR/ooxml/commit/631c08324d21b877f77512ce028648dc2fc19288))
- **text:** Skip quoted strings when finding the end of a css block ([85afadc](https://github.com/ChristopherVR/ooxml/commit/85afadc432b8a26b87a2fe2c3481aeaca9cf6785))
- **email:** Accept any well-formed header block in an eml file ([f9c639c](https://github.com/ChristopherVR/ooxml/commit/f9c639c3c4d5b79238077f43fba02503316d72ea))
- **email:** Keep mixed text parts beside an html alternative ([1e59e9c](https://github.com/ChristopherVR/ooxml/commit/1e59e9c4aeca073ebf3adb2522662c227e1f0179))
- **docx:** Keep EQ overstrike parsing linear on long blank runs ([a914078](https://github.com/ChristopherVR/ooxml/commit/a9140780240d755578222ca5143757a91a6e0f2a))
- **xlsx:** Give back pivot value formats from cells that leave the body ([1774a8f](https://github.com/ChristopherVR/ooxml/commit/1774a8fb2e05bef47a986c3d97330f60202ef02e))
- **xlsx:** Make zoom and view switches non-undoable, like Excel ([add92a0](https://github.com/ChristopherVR/ooxml/commit/add92a00e4c8b9bf6c2c8158585ab91573246455))
- **xlsx:** Share the thread-ness of a comment between collaborators ([a4e832b](https://github.com/ChristopherVR/ooxml/commit/a4e832b069c97ae1cce5fe2b0da0a55f7d9396ce))
- **xlsx:** Address review of notes, accessibility and proofing ([0284b7f](https://github.com/ChristopherVR/ooxml/commit/0284b7f427887f564cf9a95ad594fb44a98765f7))
- **xlsx:** Rewrite, copy and refresh charts held by groups ([807d73c](https://github.com/ChristopherVR/ooxml/commit/807d73c74c6c9a4e960c12a65035e37b197470f4))
- **xlsx:** Refuse to rebuild groups that hold content the model lacks ([be400d8](https://github.com/ChristopherVR/ooxml/commit/be400d8a72e63315846e79291d046b30328216e3))
- **xlsx:** Ungroup by exact EMU scale and keep two-cell anchors ([c97101d](https://github.com/ChristopherVR/ooxml/commit/c97101d705317c9be06052b8d0408faafc566111))
- **xlsx:** Keep charts out of group changes while shared ([856194a](https://github.com/ChristopherVR/ooxml/commit/856194a6309f76c472da90b4d176bf4b2d30ca5b))
- **xlsx:** Report grouped pictures and charts as not drawn in PDF ([9d23054](https://github.com/ChristopherVR/ooxml/commit/9d2305435f90680f323d9f0167e029b4f61b5128))
- **xlsx:** Number regrouped groups, pair-check reorder and label group items ([47a037b](https://github.com/ChristopherVR/ooxml/commit/47a037b13e1444574df66b2fa6819a1f1f126f1e))
- **xlsx:** Match Excel text order, date range arguments, LAMBDA depth ([8a5b37b](https://github.com/ChristopherVR/ooxml/commit/8a5b37b25a3d63260362780e7622c8654ef763db))
- **xlsx:** Cover the full recorded text order and fix kana weights ([26118f0](https://github.com/ChristopherVR/ooxml/commit/26118f0754581a7e3533bbee05786320199b2a81))
- **xlsx:** Move sort states and split band-crossing ranges as Excel ([34174f4](https://github.com/ChristopherVR/ooxml/commit/34174f44cb6de32b04004c5f16246e0675fdbf82))
- **xlsx:** Keep Excel's split order, anchors and prompts for band shifts ([dfb5c13](https://github.com/ChristopherVR/ooxml/commit/dfb5c132e797386f2cfb5468d2169517eba137ee))
- **xlsx:** Rebase multi-range rules, table delete spans, sort bands ([79528b1](https://github.com/ChristopherVR/ooxml/commit/79528b17eac903b1be801f16f3d7f5d30d4b2f8a))
- **xlsx:** Rewrite multi-range rule formulas per range on band shifts ([41eae1f](https://github.com/ChristopherVR/ooxml/commit/41eae1f055d8ccb0c5192e8e34561552cf502e39))
- **xlsx:** Harden the PivotTable Fields pane after review ([2c292d3](https://github.com/ChristopherVR/ooxml/commit/2c292d33682800490f627728e60ded3f75449f48))
- **xlsx:** Harden @mention input, caret handling and searches ([e87fe27](https://github.com/ChristopherVR/ooxml/commit/e87fe277622bf9a16f9c02e56896f8caf825f8d0))
- **xlsx:** Harden .ods linked cells, limits and function names ([843918f](https://github.com/ChristopherVR/ooxml/commit/843918f2fe22a4553b44aa0c9ba283eb4d141319))
- **docx:** Measure accented and typographic text in fontless PDFs ([1c3df0e](https://github.com/ChristopherVR/ooxml/commit/1c3df0e023974b8e66c83ceb2223da8df672eea6))
- **docx:** Keep Word leading of Office fonts in fontless PDFs ([6815b24](https://github.com/ChristopherVR/ooxml/commit/6815b244882d19b44caaf13707722f60d26532c0))
- **docx:** Turn absolute VML shapes by their style rotation ([90c0de9](https://github.com/ChristopherVR/ooxml/commit/90c0de98aa3626daf3378c7e1552c010d4f13175))
- **docx:** Band from the first column when the style leaves it plain ([afd0081](https://github.com/ChristopherVR/ooxml/commit/afd0081190f9189884a1ecef8873b9b42c8db293))
- **docx:** Keep a math zone inline beside a space or tab ([d643175](https://github.com/ChristopherVR/ooxml/commit/d643175897eebbc4a1061b885644a7404bea3d43))
- **docx:** Move a line pushed past the page by a wrap to the next page ([01704b8](https://github.com/ChristopherVR/ooxml/commit/01704b8309d47f033374563df80eb1cdf3dbfc5a))
- **xlsx:** Trim names and spelling tokens in linear time ([cf83411](https://github.com/ChristopherVR/ooxml/commit/cf834119791a133753c70f60804b09c9a849c1f8))
- **docx:** Keep narrow auto-fit table columns inside the draft paper ([491a00f](https://github.com/ChristopherVR/ooxml/commit/491a00f88c977811d4b6d3dd3254a167fef9d6c5))
- **docx:** Keep a repeated table header's caret on its first page ([31d2d19](https://github.com/ChristopherVR/ooxml/commit/31d2d1972f274e672a5e14366784346113a9528b))
- **docx:** Keep paragraphs whose w:framePr neither sizes nor moves them in the flow ([18cec52](https://github.com/ChristopherVR/ooxml/commit/18cec52e83cf6559281048bea330d63443f6e96d))
- **docx:** Number no line when w:lnNumType has no w:countBy ([8c305c8](https://github.com/ChristopherVR/ooxml/commit/8c305c88d2fec248b6005b4c68456b7cc68cb566))
- **docx:** Leave header and footer text over their own drawings before mode 15 ([0bc4c43](https://github.com/ChristopherVR/ooxml/commit/0bc4c4331c2766443ec435befa12d31754b20c38))
- **docx:** Draw a font nobody has with Word's default for its font class ([d04ce1d](https://github.com/ChristopherVR/ooxml/commit/d04ce1d0ced9c1fdb5e28e5cdb68fa44ec2a150c))
- **docx:** Let the paragraph style win over the table style's run properties ([564d6ff](https://github.com/ChristopherVR/ooxml/commit/564d6ffad47b5f5fd3029db4d015fa182442e21c))
- **docx:** Widen runs of spaces under balanceSingleByteDoubleByteWidth ([c2781a7](https://github.com/ChristopherVR/ooxml/commit/c2781a74729982f0aa6c7498e072109729e3c6d2))
- **docx:** Read raw line feeds and tabs inside w:t as spaces ([a33c328](https://github.com/ChristopherVR/ooxml/commit/a33c3287b2c7263f448f8828ad1e2598a898aa1a))
- **docx:** Size automatic-width tables of percentage cells like Word ([5645bb3](https://github.com/ChristopherVR/ooxml/commit/5645bb32de38a2e6c3e3ad15673b441b2a12e492))
- **docx:** Find bookmarks inside text boxes for cross-reference fields ([b5c6bed](https://github.com/ChristopherVR/ooxml/commit/b5c6bed3cd93806cb7f5d3af511738cf75f168fe))
- **docx:** Keep a continuous column band unbalanced when a column break ends it ([9cc0b93](https://github.com/ChristopherVR/ooxml/commit/9cc0b932a3f0155ac7f3b7dbabfd499846aa6b8c))
- **docx:** Wrap the text after a floating table around its place in the same pass ([cf0f63c](https://github.com/ChristopherVR/ooxml/commit/cf0f63c145df3046c319bd3080bb3edc8fda95db))
- **pptx:** Draw EMF and WMF pictures in the PDF export ([bd35e74](https://github.com/ChristopherVR/ooxml/commit/bd35e74756e47cd46f97ef14aaaf929806fae912))
- **pptx:** Inherit the capitalisation of the master text styles ([f66b729](https://github.com/ChristopherVR/ooxml/commit/f66b729da5eb24cc41f1c35bb05359b702ddcf94))
- **pptx:** Keep the text of flipped shapes unmirrored ([ab2d1ec](https://github.com/ChristopherVR/ooxml/commit/ab2d1ec84faf5663bc1ab592468a53e5ab885797))
- **pptx:** Draw no bullet on a paragraph without text ([bae8283](https://github.com/ChristopherVR/ooxml/commit/bae82835cdcfdfff11d595a9e5d69cfb7cd55dcf))
- **pptx:** Let the nearest slide background hide the ones above it ([0d5aedd](https://github.com/ChristopherVR/ooxml/commit/0d5aedd2f3c003e7bbbf371746bd97f003eb9b42))
- **xlsx:** Size rows without a saved height to their fonts when printing ([5f6d173](https://github.com/ChristopherVR/ooxml/commit/5f6d173f30df573e4ad94dd0e7f324b728de4566))
- **xlsx:** Leave out the blank pages that end a printed sheet ([0c17059](https://github.com/ChristopherVR/ooxml/commit/0c17059e5ff6c221bf262870a82e4fd2f60335b7))
- **email:** Read an eml whose header holds a stray control character ([567de9d](https://github.com/ChristopherVR/ooxml/commit/567de9d3e0bb048a76dd18c65574c5d15d57e32a))
- **docx:** Match pdf running lines a point apart across pages ([c598519](https://github.com/ChristopherVR/ooxml/commit/c598519b4c017c108117cb6fdd277edb46e67875))
- **docx:** Keep numbered labels that open pdf pages out of the running head ([7dc7a14](https://github.com/ChristopherVR/ooxml/commit/7dc7a14609895cebfd568069279d98d2d6c30a17))
- **docx:** Read bookmarks that start between paragraphs ([b02f497](https://github.com/ChristopherVR/ooxml/commit/b02f497347bb569dc0c67a9bdd3ef2747cbc3836))
- **docx:** Draw a missing symbol font's codes as word's glyph 0 box ([eb073cb](https://github.com/ChristopherVR/ooxml/commit/eb073cbe9ec1f3b76f2a4faf3a431fe28f7e1218))
- **pptx:** Draw the theme picture a background p:bgRef selects ([7261029](https://github.com/ChristopherVR/ooxml/commit/72610296ffcc4677739b606216e99395c68b52a3))
- **xlsx:** Size automatic rows to the font family, not only the size ([478cc19](https://github.com/ChristopherVR/ooxml/commit/478cc19a071da90640599300646a8b9481e6820a))
- **docx:** Keep a pdf page holding only its foot as a page of its own ([52bfaf0](https://github.com/ChristopherVR/ooxml/commit/52bfaf024b6f67e451dac1a7dda9e8e788a4fe54))
- **docx:** Keep the room above a pdf page that starts lower ([62992a3](https://github.com/ChristopherVR/ooxml/commit/62992a3f3694a1aa303beb4d01b5a45aca018c24))
- **docx:** Make a pdf page number shown from page 2 on a footer ([24fb7e6](https://github.com/ChristopherVR/ooxml/commit/24fb7e63e8bce21fafe17970bf923688f004ffed))
- **docx:** Draw a missing charset 02 font with word's symbol font ([a4cc25e](https://github.com/ChristopherVR/ooxml/commit/a4cc25e7ca11900727f9d3f6e466b7b66b9f5264))
- **pptx:** Recolour a part's own background picture for every renderer ([2c4f2e6](https://github.com/ChristopherVR/ooxml/commit/2c4f2e6c2edf5481d28c3ec26cd825a234181ca9))
- **xlsx:** Size automatic rows to bold and italic faces too ([ef0932e](https://github.com/ChristopherVR/ooxml/commit/ef0932e6f5f6240d4541b09ec16187153abfa042))
- **drawingml:** Allow time for the first svg backend load ([31aac42](https://github.com/ChristopherVR/ooxml/commit/31aac422fb2b88eb9dd30000a1b3c24ab4c3e383))

### Performance

- **docx:** Load the PDF writer when exporting ([6e50dce](https://github.com/ChristopherVR/ooxml/commit/6e50dced84cc596c7c74ed902cad1636275c39d8))
- **docx:** Share preset geometry with Word layout ([9c7b782](https://github.com/ChristopherVR/ooxml/commit/9c7b7823166c9ba89f2d449c6500b50f7ff446f7))
- **email:** Frame at most twelve nested boxes in a printed body ([3df7b35](https://github.com/ChristopherVR/ooxml/commit/3df7b35ce39cd5ef99b57ab33edda9102c0df465))
- **pptx:** Keep chart baselines without serialising workbook bytes ([5396fec](https://github.com/ChristopherVR/ooxml/commit/5396fec78ad63b6f29a5462800e0d576872c6da9))
- **xlsx:** Load the signature verifier only for a signed workbook ([304eccf](https://github.com/ChristopherVR/ooxml/commit/304eccfff48ac68751b39c308dafc7c6cd7f9cc5))
- **xlsx:** Import SmartArt, chart and 3D model code by file ([5b7903f](https://github.com/ChristopherVR/ooxml/commit/5b7903fd54834fa3358fed5f575774217392d1a3))
- **xlsx:** Keep the document properties out of the links entry ([61f582a](https://github.com/ChristopherVR/ooxml/commit/61f582a64417125d2dd617968297b106e3c6747c))
- **i18n:** Give the English options strings a file of their own ([f1cc949](https://github.com/ChristopherVR/ooxml/commit/f1cc94980a7de3753dea4256d6c00899c7bd2822))
- **xlsx:** Load only the display locale's shared UI strings ([eecd51f](https://github.com/ChristopherVR/ooxml/commit/eecd51f3f50911583ebc27225af621fc5a69ce76))
- **xlsx:** Keep conditional-format reads in a calc read scope ([d7198df](https://github.com/ChristopherVR/ooxml/commit/d7198df0eb8c1b116f0d70a52536d299d3837133))
- **docx:** Copy cached paragraph layouts without structured clones ([9702481](https://github.com/ChristopherVR/ooxml/commit/97024817227d9e3f0cc6b4ba9e60fc8f05d24ff0))
- **docx:** Remember text widths for a layout session or call ([1daf14c](https://github.com/ChristopherVR/ooxml/commit/1daf14cc8ee9ebc3f0b0a5f9f34aa765dda868e6))
- **pptx:** Parse repeated SmartArt definition parts once per load ([8bb0c86](https://github.com/ChristopherVR/ooxml/commit/8bb0c862f6b6cd92001ba0b392c767c5feca5924))
- **xlsx:** Scan formula rows and fall back to the xml reader per row ([ca62162](https://github.com/ChristopherVR/ooxml/commit/ca62162d3f1382d48a3237af35950b7952d676d4))
- **xlsx:** Find source drawing ids once per part, after the cell data ([99b0082](https://github.com/ChristopherVR/ooxml/commit/99b0082438ab37db334136378b165d6703205b25))
- **pptx:** Resolve chart style colours without an XML round trip ([d6184de](https://github.com/ChristopherVR/ooxml/commit/d6184dea8dec3c40fcbb2d0057aa19cdeb2f8bb9))
- **docx:** Reuse revision ranges of blocks an edit left alone ([ef68d2b](https://github.com/ChristopherVR/ooxml/commit/ef68d2b66a16b48c8b573c8d2adc555e8f4cf396))
- **digest:** One slice-by-4 crc32 with native zlib for long inputs ([99b9324](https://github.com/ChristopherVR/ooxml/commit/99b9324f37eab244f3fcf435099d201e1d626008))
- **opc:** Inflate zip entries natively and in larger guarded slices ([b94828b](https://github.com/ChristopherVR/ooxml/commit/b94828b51d14900a2cce38ab71742dacc430c0bd))
- **opc:** Load jszip on the first openZip, not with opc/zip-limits ([3801569](https://github.com/ChristopherVR/ooxml/commit/3801569358870c415d36d2ec1d4ed212292cf681))
- **visio:** Read package parts from the validated zip headers ([9225caa](https://github.com/ChristopherVR/ooxml/commit/9225caaa7c58c4f27ea029a3eae37b8c17854341))
- **visio:** Edit drawings with Visio CFF masters without copying pages ([b1378d8](https://github.com/ChristopherVR/ooxml/commit/b1378d842e864765a170b94d77ea23d030805489))
- **visio:** Scale the cells an edit indexes with its memory budget ([f1521b1](https://github.com/ChristopherVR/ooxml/commit/f1521b165120d684a4db892a2f1e02c170e8ac9f))
- **docx:** Splice changed body blocks into the saved document part ([61f92bf](https://github.com/ChristopherVR/ooxml/commit/61f92bf36fc5882472df9caf324ab4e95e8e44f1))
- **xlsx:** Keep conditional-format statistics the edit did not reach ([8828991](https://github.com/ChristopherVR/ooxml/commit/8828991f55320437201a6c45154ca5f54b43b549))
- **visio:** Resolve each theme colour once per read ([dcfea8b](https://github.com/ChristopherVR/ooxml/commit/dcfea8b3182e0b00f72a6e7f360eae935aed6662))
- **visio:** Check reserved namespace bindings in the xml pre-scan ([acfa1db](https://github.com/ChristopherVR/ooxml/commit/acfa1db951a54760ac6e8d2fb4b68d6f7769bc7f))
- **docx:** Read styles, settings and other parts with the lite parser ([44d35bf](https://github.com/ChristopherVR/ooxml/commit/44d35bf14e072e8bf3520e3be7b62c4a15290793))
- **docx:** Copy the loaded model for the save base without structuredClone ([825d5ed](https://github.com/ChristopherVR/ooxml/commit/825d5ed4042d8f034c70ad155b32773ff9961606))
- **digest:** Share one node zlib lookup and a single crc32 table ([45ccb04](https://github.com/ChristopherVR/ooxml/commit/45ccb04ee8988d5e2d98f6f4d332bb382676cb53))
- **ui:** Load the SmartArt engine on first use in Word and Excel ([1c897a9](https://github.com/ChristopherVR/ooxml/commit/1c897a9b43bb063f7ddd1452a7b0aa7627ee8cc2))
- **docx:** Load the chart engine only for a document with a chart ([a566be2](https://github.com/ChristopherVR/ooxml/commit/a566be2b1e07b958ec4251f16ec780f047a00a8f))
- **xlsx:** Compare sorted texts by keys built once per row ([2b24e1f](https://github.com/ChristopherVR/ooxml/commit/2b24e1f06b34ac22c7833eff59e9d9d6c24619ff))
- **visio:** Load the legacy vsd reader only for a vsd file ([1c1f978](https://github.com/ChristopherVR/ooxml/commit/1c1f978a832d968f10add23e047f184ee5d94b2d))
- **docx:** Load the smartart engine only for a document with smartart ([191465b](https://github.com/ChristopherVR/ooxml/commit/191465b6aa20fb789d7a36b37bca894b5ac4b468))
- **ui:** Load word's smartart ui on first use and skip it per key ([cc40286](https://github.com/ChristopherVR/ooxml/commit/cc4028690c4dd9b933f811483c490fb7925f18ce))
- **visio:** Load the chart engine only for a drawing with a chart ([965bdd8](https://github.com/ChristopherVR/ooxml/commit/965bdd8d1fc5e11256a93bcf2acca402aff9657a))
- **collab:** Load collaboration only when a document is shared ([a481a18](https://github.com/ChristopherVR/ooxml/commit/a481a18381b6943e1a30a4ea2cd3fc0d09c788a6))
- **docx:** Check word's edit guards on changed blocks only ([a85db4d](https://github.com/ChristopherVR/ooxml/commit/a85db4d5cf3a455c523bd599f54e5b597a0b5113))
- **xlsx:** Load the chart engine only for a workbook with a chart ([fd9a756](https://github.com/ChristopherVR/ooxml/commit/fd9a756723773295de958a231f6180070b8ccda1))
- **drawingml:** Load the tiff decoder only for a tiff picture ([0ecc459](https://github.com/ChristopherVR/ooxml/commit/0ecc45986eae26cea62b528d165b9805dfbfbc5a))
- **ui:** Load the google fonts catalogue only when fonts download ([9264584](https://github.com/ChristopherVR/ooxml/commit/9264584b07037e181478ab12af334432b76dfd53))
- **xlsx:** Load the shape geometry and smartart engine on demand ([024eaf7](https://github.com/ChristopherVR/ooxml/commit/024eaf7d2e471f729b090d200609f584b05c4bf8))
- **ui:** Draw excel's shapes gallery once the geometry loads ([b77b23a](https://github.com/ChristopherVR/ooxml/commit/b77b23a967cb6b179144e47491ddb78bb162f674))

### Refactor

- **xlsx:** Load links and connections on demand, keep caches as data ([2507c2a](https://github.com/ChristopherVR/ooxml/commit/2507c2a9b40ff3883929bcbb33d2b1348b7b0d67))

### Documentation

- Move the viewer sites into docs/<product> ([307cb77](https://github.com/ChristopherVR/ooxml/commit/307cb77907807312f7885c7bf01a2fb7b26ba2d5))
- Group the root docs by product ([c3f0193](https://github.com/ChristopherVR/ooxml/commit/c3f019334e159dd2f029239fb4d456bfe1fa6c3a))
- Fix stale paths and facts across the repository docs ([de93b8f](https://github.com/ChristopherVR/ooxml/commit/de93b8f758e3ef9512111e2c9134fcf1934bba83))

### Testing

- **docx:** Account for PDF paragraph marks in table pagination checks ([be6fddf](https://github.com/ChristopherVR/ooxml/commit/be6fddf1ec8cac398059d994e9b155ea6b6102c1))
- **docx:** Verify Word paragraph marks and formatting ([47a9eb0](https://github.com/ChristopherVR/ooxml/commit/47a9eb09ee99605b50fc91522609069f92ce538e))
- **docx:** Assert native PDF paint and text ordering ([fdcaf20](https://github.com/ChristopherVR/ooxml/commit/fdcaf20ecec02e8103a595249220f39ee7bb95f1))
- **docx:** Read selectable bullets and rotated paragraph marks ([46c602e](https://github.com/ChristopherVR/ooxml/commit/46c602edb822c09f038102f67b103f00bcbbc417))
- **docx:** Preserve pagination and native PDF checks ([46355de](https://github.com/ChristopherVR/ooxml/commit/46355de62f67f4787a476785024e33a6c4ef51a1))
- **docx:** Cover a pdf column sharing the first baseline of its region ([a526f2a](https://github.com/ChristopherVR/ooxml/commit/a526f2aaa00257a662294b33467aa594624181be))
- **pdf:** Give the distinct flate picture budget test room on CI ([8a4eee3](https://github.com/ChristopherVR/ooxml/commit/8a4eee36422c5292c5bfc17ecd6fc82280ac40f5))
- **xlsx:** Record new public exports in the surface snapshot ([79a4df9](https://github.com/ChristopherVR/ooxml/commit/79a4df9d4f20420a06408101df5f92ff26c3e4e7))
- **xlsx:** Record the field area exports in the public surface ([6dce3db](https://github.com/ChristopherVR/ooxml/commit/6dce3db2ac9bb772a6bbe9154e2059e2a62a4a1a))
- **xlsx:** Record the mention helpers in the public surface ([c60da78](https://github.com/ChristopherVR/ooxml/commit/c60da78612bf70b3752a4b0e56a2ca69df015d0c))
- **xlsx:** Cover the link and connection fixtures in the integration run ([63c516b](https://github.com/ChristopherVR/ooxml/commit/63c516b1c8554c0b70f43030afbef075364d0547))
- **docx:** Assert the blank last page as a literal string ([084b758](https://github.com/ChristopherVR/ooxml/commit/084b758d5c8e3e0569afa269337a7734fe19ac22))

### Styling

- **email:** Format the review fixes ([69be903](https://github.com/ChristopherVR/ooxml/commit/69be90356cf5bedc8e152d5c040e6dcd70df87b5))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 12 updates ([#711](https://github.com/ChristopherVR/ooxml/issues/711)) ([4520757](https://github.com/ChristopherVR/ooxml/commit/4520757d498a68927249e397b3b223c9d49dccc8))

### Chores

- **docx:** Remove unused helpers after corpus merge ([fdc9441](https://github.com/ChristopherVR/ooxml/commit/fdc944175d40b20c14039af38b253f605f06c940))

## [2.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.10.0) - 2026-12-03

### Features

- **email:** Import .eml and .msg messages and print them to pdf ([a1eec87](https://github.com/ChristopherVR/ooxml/commit/a1eec87b394086487998c48e341e3fcc6a824ab1))

### Bug Fixes

- **xlsx:** Center scaled Calc text before font rounding ([17d3db8](https://github.com/ChristopherVR/ooxml/commit/17d3db80d2557178ea2d74c3dcfec446bdc9f721))
- **docx:** Honor widow control when oversized rows split ([b331a25](https://github.com/ChristopherVR/ooxml/commit/b331a25684a89ed2dd8cfe432b2a0f82e08f5c3d))
- **chart:** Align Calc column and combination print geometry ([5eaf8f5](https://github.com/ChristopherVR/ooxml/commit/5eaf8f5ee625c2a30167a49df994bc41b0b60769))
- **docx:** Place DrawingML offsets in whole twips ([d2dd13f](https://github.com/ChristopherVR/ooxml/commit/d2dd13fa2d47797f1ef25decd355bd554d42c86b))
- **docx:** Preserve Symbol list tabs in PDF text ([f575901](https://github.com/ChristopherVR/ooxml/commit/f575901169c37e620b85474e9ddcaa7ef4276fe8))
- **xlsx:** Align scaled Calc text to printer metrics ([3d127be](https://github.com/ChristopherVR/ooxml/commit/3d127bed608abe921d475c910d86cd3579309884))
- **docx:** Respect formatting sessions in Word PDF text ([201b263](https://github.com/ChristopherVR/ooxml/commit/201b2637339761b9ce59dc2d61daa6898636243a))
- **chart:** Match Calc histogram and legend bounds ([dfe45bf](https://github.com/ChristopherVR/ooxml/commit/dfe45bf0bf12367574d63e555d1ea832c4b1947a))
- **docx:** Confine Symbol list tabs to embedded glyphs ([03e5467](https://github.com/ChristopherVR/ooxml/commit/03e5467d615f8b87ce0f1032ed659351a88db320))
- **xlsx:** Join unequal Calc PDF cell borders ([de8c3a0](https://github.com/ChristopherVR/ooxml/commit/de8c3a0b7e6dfd8cc05df73b31aaa5bc74495f81))
- **docx:** Align floating tables on Word border geometry ([568eabe](https://github.com/ChristopherVR/ooxml/commit/568eabe4c94a4448a76f4182d28e1b335ed849c1))
- **chart:** Position Calc secondary axis labels ([dba1188](https://github.com/ChristopherVR/ooxml/commit/dba118878e0f2175bb1b58d97f71e3636a7a5694))
- **docx:** Snap offset floating table borders from their origin ([c9bab11](https://github.com/ChristopherVR/ooxml/commit/c9bab117e95902db459a3929bfba899f45cefe1e))
- **xlsx:** Position Calc zoomed worksheet text in logical units ([a4956a7](https://github.com/ChristopherVR/ooxml/commit/a4956a72f692fc3298aa83e847c40c5c592f12e5))
- **xlsx:** Use Calc printer advances for wrapped cell text ([d51fb19](https://github.com/ChristopherVR/ooxml/commit/d51fb19ba2766276070b1efdf546c4964a0982e8))
- **xlsx:** Align Calc equation fallback on the drawing grid ([41ed12c](https://github.com/ChristopherVR/ooxml/commit/41ed12c68d273d5b0305880b032e630ec2125717))
- **docx:** Shape enabled standard ligatures in Word PDF export ([317894f](https://github.com/ChristopherVR/ooxml/commit/317894fc4f2b1d6b46fd805b1c013ab86ab6922f))
- **chart:** Match Calc PDF chart placeholder typography ([22860d8](https://github.com/ChristopherVR/ooxml/commit/22860d8ec96bc368ff0dd441d30141a9e589db6f))
- **docx:** Project Word PDF text advances onto the printer grid ([65c9d81](https://github.com/ChristopherVR/ooxml/commit/65c9d81c680b50a0b444057d8e173bf34a73c0d0))
- **docx:** Preserve Word PDF paragraph and line break spaces ([c21eb26](https://github.com/ChristopherVR/ooxml/commit/c21eb26800adf1237da7d5d9b0ef19be7a473c06))
- **chart:** Map Calc PDF labels onto the drawing device ([392a4f4](https://github.com/ChristopherVR/ooxml/commit/392a4f4a441aab5e58b4e0f8f5c7dad9bc58cca4))
- **docx:** Round Word PDF line origins to five significant digits ([b61c4d2](https://github.com/ChristopherVR/ooxml/commit/b61c4d20c985db310c06738e32316f6f0bdd8640))
- **xlsx:** Snap rotated Calc PDF glyphs to the drawing grid ([5b67e5d](https://github.com/ChristopherVR/ooxml/commit/5b67e5d6b570fb0e8b7a00f90132de4ad56c867d))
- **docx:** Place right-to-left PDF formatting marks like Word ([e99530e](https://github.com/ChristopherVR/ooxml/commit/e99530ed5afe78cabe367f45614aa85f9729d869))
- **chart:** Match Calc PDF column chart captions and legends ([e8eac5c](https://github.com/ChristopherVR/ooxml/commit/e8eac5cdbf724944bfd55f820468fa4a7204aabb))
- **docx:** Interpolate JPEG pictures in Word PDF exports ([5e915b4](https://github.com/ChristopherVR/ooxml/commit/5e915b480511723ee16552608504656da57e3bb0))
- **docx:** Retain theme tint and shade byte precision ([1ef25f6](https://github.com/ChristopherVR/ooxml/commit/1ef25f665d60a58ace32d4ba3796bf82e433bfed))
- **chart:** Align Calc bubble and combination axes with print metrics ([aa431a7](https://github.com/ChristopherVR/ooxml/commit/aa431a7efe96b7de7a2b512a0ffa6a32284c8547))
- **xlsx:** Preserve rotated Calc text origins before page rounding ([c58540a](https://github.com/ChristopherVR/ooxml/commit/c58540a55a49c59a8ec3f120843197c908cb768d))
- **docx:** Evaluate if fields without a relational operator ([2540dc7](https://github.com/ChristopherVR/ooxml/commit/2540dc79fba53f455a7ff866208d5f9eb86c2e29))
- **docx:** Keep text typed in an if field's code in its tables ([8f456f1](https://github.com/ChristopherVR/ooxml/commit/8f456f16df0f3404ed5e2820a892b6651545996d))
- **docx:** Continue an oversized keep chain below a split table ([3d27b4c](https://github.com/ChristopherVR/ooxml/commit/3d27b4ce710bffacbd13a920109e64c0bbf82806))
- **docx:** Take list item spacing from the item text face in pdf import ([1e9b279](https://github.com/ChristopherVR/ooxml/commit/1e9b27901eab6610976c056170e71cd8611430b4))
- **docx:** Keep later pages' top margin when pdf page 1 starts higher ([5d9186f](https://github.com/ChristopherVR/ooxml/commit/5d9186f1a858a74293d84dabd848a8b8c9f9050c))
- **docx:** Start pdf column regions at the columns' first lines ([2e2fa49](https://github.com/ChristopherVR/ooxml/commit/2e2fa4996e68b37388cb7079146f6f967107a36e))
- **opc:** Leave oversized extended properties unread on open ([65098b2](https://github.com/ChristopherVR/ooxml/commit/65098b2368e7409533d1c9c54112f5227634d262))
- **ui:** Find the print policy anchor in linear time ([c87af3b](https://github.com/ChristopherVR/ooxml/commit/c87af3b44f58436b95930056b2da3941207d8de5))
- **docx:** Settle text boxes that push their anchor to the next page ([67e2b5d](https://github.com/ChristopherVR/ooxml/commit/67e2b5d547becc6b760700324b6b886e470647ae))
- **docx:** Drop the unused adaptRun layout helper ([b84d3b8](https://github.com/ChristopherVR/ooxml/commit/b84d3b8769a34046bf0fb09a6a549bf033faf6e8))
- **chart:** Place value-axis labels at the category axis end ([457b92e](https://github.com/ChristopherVR/ooxml/commit/457b92ed1f94d0fa968f75abf70c3ef14f1c9746))
- **pptx:** Inherit character spacing from master and layout styles ([e7177cc](https://github.com/ChristopherVR/ooxml/commit/e7177cc8c2bd00e7839b9b30c3121e89424c3e60))
- **pptx:** Follow category orientation for on-screen value labels ([725a753](https://github.com/ChristopherVR/ooxml/commit/725a75312c5ccf5acecffb5de73b9f5550439e47))

### Performance

- **docx:** Reuse paragraph layouts across column balancing trials ([b2890c5](https://github.com/ChristopherVR/ooxml/commit/b2890c5a2908344727c99728c3eec124c4d5126d))

### Testing

- **docx:** Balance columns around a wrapNone picture ([5afc79b](https://github.com/ChristopherVR/ooxml/commit/5afc79bc26629bb69ade630f9e4e5ede4efacec4))
- **docx:** Account for PDF paragraph marks in table pagination checks ([c7bbfdf](https://github.com/ChristopherVR/ooxml/commit/c7bbfdf55a1a31a7c2735857667bb03ccb21d4c6))

## [2.9.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.9.2) - 2026-12-03

### Bug Fixes

- **xlsx:** Add the native parity corpus and fix print gaps ([dfb69d8](https://github.com/ChristopherVR/ooxml/commit/dfb69d83ef0b533daef56abe2f6500ead1223b9d))
- **pptx:** Add the PDF corpus and render tiled backgrounds ([258c681](https://github.com/ChristopherVR/ooxml/commit/258c68159b2e79b361456381f320402bd89e0a3a))
- **pptx:** Preserve slide geometry and text in PDF export ([bff1e07](https://github.com/ChristopherVR/ooxml/commit/bff1e07276738f6e0e85c07233d2543d543d9ad7))
- **xlsx:** Preserve strict workbooks and match print behavior ([1470ffb](https://github.com/ChristopherVR/ooxml/commit/1470ffba417902db9218cc4059d09452dd12eedf))
- **xlsx:** Match native PDF pagination and rotated bounds ([4a6e253](https://github.com/ChristopherVR/ooxml/commit/4a6e25365069d46ff0fd7ee69922470736a681af))
- **xlsx:** Restore SmartArt, shape and cell rendering in PDFs ([1fc5088](https://github.com/ChristopherVR/ooxml/commit/1fc5088c57dc1ecb05c0452638a72aa165871ec4))
- **xlsx:** Match Calc corpus pagination with a PDF print profile ([72fde52](https://github.com/ChristopherVR/ooxml/commit/72fde528ce89a4689d49efe0d43da7cae0de48b3))
- **docx:** Place wrapping pictures after page breaks ([a813454](https://github.com/ChristopherVR/ooxml/commit/a8134544a5fabc572f798f74d36fd9db240ca2ff))
- **xlsx:** Improve Calc PDF text and table rendering ([3b8f0d1](https://github.com/ChristopherVR/ooxml/commit/3b8f0d1570a5b0bfc7070f117a09023963e9ac9e))
- **docx:** Align oversized wrapping pictures to the paper edge ([18926f7](https://github.com/ChristopherVR/ooxml/commit/18926f7b97ffbc6128d96e8cbf1af40a10847f09))
- **xlsx:** Improve Calc PDF charts and pivot reports ([92e41c7](https://github.com/ChristopherVR/ooxml/commit/92e41c714fff3feb375f19db0a12d03dc5d27449))
- **docx:** Improve table pagination and story wrapping ([4782342](https://github.com/ChristopherVR/ooxml/commit/4782342d478c2a253b5309211c8a25ccfb6ac4b8))
- **xlsx:** Match Calc pivot layouts and later chart pages ([278cd4d](https://github.com/ChristopherVR/ooxml/commit/278cd4dd968a4afe79340eda98a235262c6a69f6))
- **docx:** Match Word floating placement and area chart bounds ([ba76cae](https://github.com/ChristopherVR/ooxml/commit/ba76cae28150ac47e49b44e3833b2b15d67cb5fc))
- **xlsx:** Refresh Calc pivot totals and preserve mixed-script captions ([29be4f6](https://github.com/ChristopherVR/ooxml/commit/29be4f690600c55855fa14209ac78764d58fd9b5))
- **docx:** Match Word table spacing and merged widths ([b51478c](https://github.com/ChristopherVR/ooxml/commit/b51478c88344e0a7cc60258e1941d7c9a708fe90))
- **xlsx:** Align Calc pivot source pages and chart axes ([2fbf626](https://github.com/ChristopherVR/ooxml/commit/2fbf626f2677e6ae0ccfc1c26b485f0e78e5480a))
- **xlsx:** Match Calc array captions and printed columns ([b1fbf50](https://github.com/ChristopherVR/ooxml/commit/b1fbf50c03a3900b70651edd4b8f62f44e2a824d))
- **xlsx:** Align Calc chart plots, legends and reading order ([a62f2f1](https://github.com/ChristopherVR/ooxml/commit/a62f2f187416a0dab3619850448e230efbeefd68))
- **xlsx:** Match Calc print font metrics and wrapping ([0ace5d0](https://github.com/ChristopherVR/ooxml/commit/0ace5d0c37e9cbcd36e3757139317041528c5f4d))
- **xlsx:** Print Calc array errors and rich cell text ([0415caa](https://github.com/ChristopherVR/ooxml/commit/0415caa4997176eafaa16d5d62179a6771c76aed))
- **xlsx:** Match Calc matrix results and automatic row heights ([3166a1e](https://github.com/ChristopherVR/ooxml/commit/3166a1e2479d92076a033c9c0a8b3a246b20e4e9))
- **xlsx:** Match Calc early dates and blank pivot labels ([25f5f37](https://github.com/ChristopherVR/ooxml/commit/25f5f375e421fc9abf51e06265cfefb502ebb71a))
- **xlsx:** Preserve printed shape spacing and control captions ([30cb946](https://github.com/ChristopherVR/ooxml/commit/30cb946feaaa42b2ba02a6309901ec49902111f9))
- **xlsx:** Match Calc rich and multiline print order ([7c14261](https://github.com/ChristopherVR/ooxml/commit/7c142610ffc565d05d5b176117138c31d0ae6249))
- **xlsx:** Match Calc formula caption clipping ([917a64b](https://github.com/ChristopherVR/ooxml/commit/917a64bb12dd54e2717492a61d441bd5bced2294))
- **xlsx:** Align Calc column and combination chart PDFs ([98d61dd](https://github.com/ChristopherVR/ooxml/commit/98d61dd927b9274f69a48c6321230df68381247a))
- **xlsx:** Fit Calc accounting fill and text overflow ([79ff2f5](https://github.com/ChristopherVR/ooxml/commit/79ff2f5fc383f389d4ebe5eb8a7c7fa95ace5047))
- **xlsx:** Match Calc logical cells and SmartArt fonts ([2c00890](https://github.com/ChristopherVR/ooxml/commit/2c00890224b3fb7775a18ddc7a7c05905399417a))
- **xlsx:** Match Calc data table print cache ([b8d72a5](https://github.com/ChristopherVR/ooxml/commit/b8d72a58522e1b5e8f3c9a332a8e7a4ec5086435))
- **xlsx:** Match Calc worksheet frames and row heights ([c60211c](https://github.com/ChristopherVR/ooxml/commit/c60211c3a6682a6f96681cec424b565dde980e6d))
- **xlsx:** Match Calc extended chart gridlines ([2ab0f66](https://github.com/ChristopherVR/ooxml/commit/2ab0f6677a43eeef6a29264c1c08b43e4966d7a9))
- **xlsx:** Match Calc table styles and caption heights ([070c16a](https://github.com/ChristopherVR/ooxml/commit/070c16a7457d4c774743ee0d2218cd569c761d51))
- **xlsx:** Align Calc worksheet print rectangles ([af5b117](https://github.com/ChristopherVR/ooxml/commit/af5b117691fa3d1cd5e0af9f445e2b885fe5756d))
- **xlsx:** Fit cached SmartArt to the Calc print anchor ([8f188e6](https://github.com/ChristopherVR/ooxml/commit/8f188e611988b0e3e04505526f251dcbe1b221b5))
- **xlsx:** Measure Calc print headers with workbook fonts ([d44705c](https://github.com/ChristopherVR/ooxml/commit/d44705c041c6f66f9bd94ee5f3bf19762198b65f))
- **xlsx:** Render Calc print data bars with vector gradients ([afeb225](https://github.com/ChristopherVR/ooxml/commit/afeb225edddcb78530331d8216b46fdf83737a2c))
- **xlsx:** Draw Calc extended chart axis ticks ([0f44fe0](https://github.com/ChristopherVR/ooxml/commit/0f44fe0e4f10b4cae05629bf3782c2e88537c720))
- **xlsx:** Shape selectable Calc PDF ligatures ([1631db5](https://github.com/ChristopherVR/ooxml/commit/1631db515b5a8b5f655e828219314fd1a22af774))
- **xlsx:** Match Calc PDF glyph advance precision ([3b94d99](https://github.com/ChristopherVR/ooxml/commit/3b94d99917b4b8adbba2a2469d3ea4e019569b1c))
- **xlsx:** Match Calc tabular pivot PDF geometry ([28d7466](https://github.com/ChristopherVR/ooxml/commit/28d7466e07ed4b50a02f32aa5f67e9d4afcdd6ab))
- **xlsx:** Match Calc Chinese compact pivot PDFs ([dd5ef2e](https://github.com/ChristopherVR/ooxml/commit/dd5ef2e41081fa9b56b84defdfa168992771ba1b))
- **xlsx:** Honor Calc form control print anchors ([c9e9dae](https://github.com/ChristopherVR/ooxml/commit/c9e9dae0651bd6513cb569bf2c866bdc6cde1059))
- **docx:** Match Word section breaks and SET fields ([7c91436](https://github.com/ChristopherVR/ooxml/commit/7c914360faa550c7a3c5c0f5a68149dd92799e84))
- **xlsx:** Match Calc extended and stock chart legends ([a9a8833](https://github.com/ChristopherVR/ooxml/commit/a9a8833e2835b7ed576209fd978c8bc471c14303))
- **docx:** Match Word theme outlines and PDF contours ([f169b79](https://github.com/ChristopherVR/ooxml/commit/f169b79761127ee9a3b7953b82edd13b5e5a6945))
- **docx:** Honor Word document line grids ([804dc25](https://github.com/ChristopherVR/ooxml/commit/804dc252223e9e047f870303cc381f6d11bce715))
- **docx:** Use Word PDF coordinates for footer pictures ([40480f8](https://github.com/ChristopherVR/ooxml/commit/40480f86ad39237b82d36bfcb7eed8916e946dc1))
- **docx:** Match Word floating table pagination ([1ff214e](https://github.com/ChristopherVR/ooxml/commit/1ff214ecf34d20c03e0be5471eb1905061a9a8ac))
- **docx:** Restore committed layout and PDF scopes ([143a3f0](https://github.com/ChristopherVR/ooxml/commit/143a3f0e0deeaa80e1d25e815d14238dede77453))
- **xlsx:** Keep Calc rich text fonts across flattened breaks ([e7fe4a5](https://github.com/ChristopherVR/ooxml/commit/e7fe4a5dd6624ce6313129c327811895f9101513))
- **xlsx:** Honor the reference Calc display DPI ([becb612](https://github.com/ChristopherVR/ooxml/commit/becb612977335a1e8c298b8683245847a0b27db1))
- **docx:** Resolve cross-script Word theme fonts ([ce294b4](https://github.com/ChristopherVR/ooxml/commit/ce294b41ed5ab73a700edf36bdc46cbfe4f3e0ed))
- **docx:** Match Word superscript and subscript sizes ([16fd5ac](https://github.com/ChristopherVR/ooxml/commit/16fd5acb1c9ce2c458252aaedf5fb9f5c89e1a3d))
- **docx:** Preserve empty Word table-cell paragraphs ([8affa1e](https://github.com/ChristopherVR/ooxml/commit/8affa1ebedae871f65dca167733d512919cd5352))
- **xlsx:** Honor extended conditional formulas in Calc PDFs ([4f5e711](https://github.com/ChristopherVR/ooxml/commit/4f5e7119ebdbd779ab687a3d867652ce4a532a9b))
- **docx:** Preserve Unicode and fallback line breaks in PDF ([d7f2192](https://github.com/ChristopherVR/ooxml/commit/d7f2192da4020247c998146ec5164884229df4f2))
- **xlsx:** Match Calc theme colors and zero axis strokes ([d34c5f0](https://github.com/ChristopherVR/ooxml/commit/d34c5f0adf70bd08189b7599d505186abecb2477))
- **docx:** Match Word automatic spacing and picture leading ([f700612](https://github.com/ChristopherVR/ooxml/commit/f70061233c24fda742c4e63243f8479d89b2bd46))
- **xlsx:** Refine Calc stock and combination plot insets ([0cb60a2](https://github.com/ChristopherVR/ooxml/commit/0cb60a2061916be0a49506278923bb4690714e67))
- **docx:** Fit unwrapped VML text boxes to their text ([5417246](https://github.com/ChristopherVR/ooxml/commit/5417246d535a0f021b889bbe35e0e3e4b64e1c30))
- **docx:** Match Word page borders and line numbering ([9721e07](https://github.com/ChristopherVR/ooxml/commit/9721e07b02e760d909b795246a9231d0df62c3d5))
- **docx:** Preserve Word list tab text in PDF ([abdf27b](https://github.com/ChristopherVR/ooxml/commit/abdf27bdf80aeed3e820319f7fb9d1be46f83aaf))
- **docx:** Retain Word PDF glyph advances across runs ([294dcf0](https://github.com/ChristopherVR/ooxml/commit/294dcf082404e3958ed8c4438587f25512c0144f))
- **docx:** Size floating drawings relative to the page ([23216e3](https://github.com/ChristopherVR/ooxml/commit/23216e3f5122989c2f1b87d9c41612be53e3fbbc))
- **xlsx:** Print legacy controls with Calc appearances ([3e9a8ee](https://github.com/ChristopherVR/ooxml/commit/3e9a8eec0ee2129189577e5a47679919cc2d4f04))
- **docx:** Constrain nested AutoFit tables within their cells ([15855bb](https://github.com/ChristopherVR/ooxml/commit/15855bba47ea97e5b5ac74a13593d4bca50731aa))
- **xlsx:** Position Calc control glyphs on the print grid ([4648c98](https://github.com/ChristopherVR/ooxml/commit/4648c9817ef4003a022f28faae0e261cca588339))
- **xlsx:** Honor Calc SmartArt paragraph spacing ([f38d7bb](https://github.com/ChristopherVR/ooxml/commit/f38d7bbd1e23302232ca157b44eb7b8141873bba))
- **docx:** Match Word joins on nested table borders ([d463574](https://github.com/ChristopherVR/ooxml/commit/d463574b0ff587a6bd90030c147a1c87e80ee3ea))
- **docx:** Match Word PDF glyph width rounding ([a9f7da2](https://github.com/ChristopherVR/ooxml/commit/a9f7da2cb60c1d938ef2adc4b1c1a391dfb151cc))
- **xlsx:** Draw Calc scrollbars and spin buttons ([fbdd708](https://github.com/ChristopherVR/ooxml/commit/fbdd70892b54441840a10edf9d927187f5f44063))
- **docx:** Match Word device glyph advance rounding ([0bedebc](https://github.com/ChristopherVR/ooxml/commit/0bedebcffb2452a28858315820759cdc2021ae6a))
- **xlsx:** Size Calc chart fallback captions for print ([4558f8d](https://github.com/ChristopherVR/ooxml/commit/4558f8dc914ae9363b67b273f95a580bf5f04981))
- **geometry:** Render the snip-and-round rectangle corners ([1c3b05d](https://github.com/ChristopherVR/ooxml/commit/1c3b05df4747b80ad2349b04e77d9d9009ca7611))
- **xlsx:** Match Calc worksheet frame strokes ([ceefbab](https://github.com/ChristopherVR/ooxml/commit/ceefbab91943ecd69636d4cc95661c0cc21dd7e2))
- **xlsx:** Use Calc hairline weights in PDFs ([a4f85eb](https://github.com/ChristopherVR/ooxml/commit/a4f85eb9eda6ec1f5978c7194e00e7f4f195b1b4))
- **docx:** Match Word full-width space wrapping ([93884bf](https://github.com/ChristopherVR/ooxml/commit/93884bfeabbaa58d9cdda846ccca684c2f02b6e9))
- **xlsx:** Align imported Calc rows to the print grid ([2568001](https://github.com/ChristopherVR/ooxml/commit/2568001a79ff2579779bf41eeacb105d5ad45114))
- **docx:** Match Word contextual spacing in table cells ([ca06119](https://github.com/ChristopherVR/ooxml/commit/ca0611941774bbbedff53db3c23edb9649dd5f5d))
- **xlsx:** Eliminate seams between Calc cell fills ([2643053](https://github.com/ChristopherVR/ooxml/commit/2643053d2fd839c714764664aea29670a011548f))
- **docx:** Use Word defaults for styled table margins ([aab00e4](https://github.com/ChristopherVR/ooxml/commit/aab00e42cb9b8016b05d659a62b268d979c3f9dd))
- **docx:** Match Word leading around inline text boxes ([88700b4](https://github.com/ChristopherVR/ooxml/commit/88700b4055e5c53b64660cb340b83454c7e51976))
- **xlsx:** Position Calc headers on the native print grid ([a61c439](https://github.com/ChristopherVR/ooxml/commit/a61c43985a60d9fe44a394de1fc5e67e149ca52b))
- **docx:** Include Word inline shape effect height ([2de83da](https://github.com/ChristopherVR/ooxml/commit/2de83da6c733dd982422dab40de248906de0a433))
- **xlsx:** Match Calc PDF text coordinate precision ([5095e16](https://github.com/ChristopherVR/ooxml/commit/5095e16887967eecd8cb20b5ef710e28aec04667))
- **docx:** Match Word inline text-box PDF coordinates ([03de5cd](https://github.com/ChristopherVR/ooxml/commit/03de5cd9694b3cef7243ffb22b5522c54ceb39dc))
- **xlsx:** Match Calc centered text and cell clipping ([1838d52](https://github.com/ChristopherVR/ooxml/commit/1838d52d4cee05ce39d9619eeebe0fc930265ea0))
- **xlsx:** Recompute Calc automatic rows with border flags ([e95b7fb](https://github.com/ChristopherVR/ooxml/commit/e95b7fb1d60ada3f64fff6b42625cfef0dadb5e3))
- **xlsx:** Match Calc shape tint and stroke precision ([3bb8d07](https://github.com/ChristopherVR/ooxml/commit/3bb8d07e00f356e0dd130a2e3b91dfff84299b12))
- **docx:** Match Word rotated table-cell pagination ([7d078ad](https://github.com/ChristopherVR/ooxml/commit/7d078ad4cc4d5a3e8cef76ca470b84023bae1b66))
- **xlsx:** Fit Calc color-scale rows to the reference display ([d2865a3](https://github.com/ChristopherVR/ooxml/commit/d2865a33ebe2055fa9ee7ffddeb03359945bdebd))
- **xlsx:** Use whole-percent Calc fit-to-page scaling ([57c90ab](https://github.com/ChristopherVR/ooxml/commit/57c90ab9b855557edff10b6175c5fea9f745adc5))
- **docx:** Match Word floating text box insets and color ([548212a](https://github.com/ChristopherVR/ooxml/commit/548212acab230e57a7aa0f0f3dbc2ca630789492))
- **xlsx:** Measure Calc right alignment before font rounding ([14de332](https://github.com/ChristopherVR/ooxml/commit/14de332de166e37030f3f8c8ea90b816046cc8e5))
- **docx:** Match Word small caps on the PDF device grid ([b1973a7](https://github.com/ChristopherVR/ooxml/commit/b1973a7e3df202fbbf1af5e0e469a309f53d537d))
- **xlsx:** Match Calc line chart legend measurements ([fcb8bd9](https://github.com/ChristopherVR/ooxml/commit/fcb8bd965592edd5e5ec38b38dd19530c7785418))
- **xlsx:** Match Calc worksheet font zoom rounding ([9c3a8a9](https://github.com/ChristopherVR/ooxml/commit/9c3a8a9834f1cef72de09e4377ba891e23421c3d))
- **docx:** Match Word ties on the PDF column grid ([31f6f0b](https://github.com/ChristopherVR/ooxml/commit/31f6f0b4f8fceca74273c911c92b8e63fd15a6b0))
- **xlsx:** Print rotated SVG worksheet pictures ([178908e](https://github.com/ChristopherVR/ooxml/commit/178908e5065eeacf3ad4accda9a790fd24d86615))
- **xlsx:** Reserve Calc header lines for picture fields ([7c3e822](https://github.com/ChristopherVR/ooxml/commit/7c3e822d2f6d7fb994d10f52e713c4d1b90024b4))
- **docx:** Reserve Word inline drawing effect bounds ([9f1afa7](https://github.com/ChristopherVR/ooxml/commit/9f1afa7b9a0b8aee74e4c6c7be4c7b6e73259594))
- **xlsx:** Preserve equation fallback typography in PDF ([4567ff9](https://github.com/ChristopherVR/ooxml/commit/4567ff9117a5df69d18f972d4c48daaa2b34cf22))
- **docx:** Match Word grouped drawings in floating tables ([98a6a74](https://github.com/ChristopherVR/ooxml/commit/98a6a74b160be6823a24fc8846875d712aa71a73))
- **xlsx:** Render Calc PDF sparkline bars and markers ([9e068f4](https://github.com/ChristopherVR/ooxml/commit/9e068f4ff7c2d3517d2a37120d01eb01845f28b7))
- **docx:** Reserve Word binding gutters in page layout ([236d7fa](https://github.com/ChristopherVR/ooxml/commit/236d7fae454e50821845a4728a47375aeff5751c))
- **xlsx:** Keep Calc drawing ink beyond the used grid ([6354fb4](https://github.com/ChristopherVR/ooxml/commit/6354fb4fc6ef2e448489baf4c246d34fb86316ef))
- **docx:** Match Word RTL alignment on the PDF grid ([35bdcfe](https://github.com/ChristopherVR/ooxml/commit/35bdcfe6f8a40cd51b11e4aa76026719b5ddd231))
- **xlsx:** Trim Calc frame strokes at page splits ([5ab056a](https://github.com/ChristopherVR/ooxml/commit/5ab056ab4bacb298444a7168fa5a0a1be359f505))
- **xlsx:** Position Calc margins on the printer grid ([cee2b60](https://github.com/ChristopherVR/ooxml/commit/cee2b60c94d2fda24281a3265ebe53813425ecc1))
- **xlsx:** Remeasure wrapped Calc rows at reference DPI ([30a3247](https://github.com/ChristopherVR/ooxml/commit/30a3247d77320b54035688a029ae92a9498e4602))
- **docx:** Preserve Word empty paragraph marks in PDF ([5fb0e37](https://github.com/ChristopherVR/ooxml/commit/5fb0e3723f6d8a5978766e96483c837ee292d265))
- **xlsx:** Match Calc wrapped row height and baseline metrics ([2e16e9f](https://github.com/ChristopherVR/ooxml/commit/2e16e9fb04770bbccd69cebae7b0d0bf5b3ab829))
- **xlsx:** Paint Calc frame borders in row order ([061f543](https://github.com/ChristopherVR/ooxml/commit/061f543d7d60abb8e83834a9502f034a6e4c28c5))
- **docx:** Align VML frames and underlines to Word grids ([5126119](https://github.com/ChristopherVR/ooxml/commit/5126119b481ab10bd6578ff690102aeb7b6d4f9d))
- **xlsx:** Snap Calc-authored row heights to printer units ([5b03dbe](https://github.com/ChristopherVR/ooxml/commit/5b03dbec76217744b6bbcf89e862d9cc3b7c560d))
- **docx:** Limit automatic English hyphenation to English text ([bec0fae](https://github.com/ChristopherVR/ooxml/commit/bec0faea6ee6526ed08c7a6e6951fc5cf41ef541))
- **xlsx:** Center Calc print areas in document twips ([2b63245](https://github.com/ChristopherVR/ooxml/commit/2b63245fe6a48db90d803e1adebc0ea489d32a10))
- **pptx:** Keep no-fill table cell edges through load and save ([51beb95](https://github.com/ChristopherVR/ooxml/commit/51beb956bd770ccb089eeef5ca7cd0f355df6347))
- **pdf:** Scale SVG text runs to textLength with spacingAndGlyphs ([0ccb52a](https://github.com/ChristopherVR/ooxml/commit/0ccb52a49062de81be361353325c7eac12175fc7))
- **pptx:** Fix text paragraphs, font advances and SmartArt in PDF export ([5b0fa9a](https://github.com/ChristopherVR/ooxml/commit/5b0fa9ab6663ac813b276d6a57d1992b085fc0ab))
- **chart:** Draw pie explosion, first angle, hole size and outlines ([d54a227](https://github.com/ChristopherVR/ooxml/commit/d54a227e14f0ea5e8a4747d2cfa034ded92b6711))
- **docx:** Use the paragraph mark for legacy picture leading ([2f40161](https://github.com/ChristopherVR/ooxml/commit/2f40161f35118ed9774a3517049c0dc598015877))
- **xlsx:** Preserve proportional advances in Calc chart captions ([4e260b3](https://github.com/ChristopherVR/ooxml/commit/4e260b3c63c8ce15ef4ecba2433ba68573284167))
- **xlsx:** Preserve Calc header font styles and advances ([523208b](https://github.com/ChristopherVR/ooxml/commit/523208b7144efa64b630e44b86c11a100bf906a0))
- **docx:** Balance the final columns after earlier wrapping floats ([6d3d84f](https://github.com/ChristopherVR/ooxml/commit/6d3d84fa5360a4d63b7acec67fb2abad5328b96e))
- **xlsx:** Resolve localized Chinese fonts in Calc PDFs ([7b58cd0](https://github.com/ChristopherVR/ooxml/commit/7b58cd0401aa61628514bf242d3de2af5f5e3230))
- **docx:** Preserve DrawingML picture opacity in PDF ([13da109](https://github.com/ChristopherVR/ooxml/commit/13da1097808705cf4a0c4d8649e72086e9d54f48))
- **xlsx:** Position Calc header and footer fields on the twip grid ([868cb86](https://github.com/ChristopherVR/ooxml/commit/868cb86e42ff3d1e6f609bac109690a42b915c71))
- **docx:** Load picture media from nested table cells ([dfa55aa](https://github.com/ChristopherVR/ooxml/commit/dfa55aabd84f7c384d69ea0b498748325c172bfb))
- **docx:** Keep text visible in exact-height table rows ([2b0ccae](https://github.com/ChristopherVR/ooxml/commit/2b0ccae2edf92c1906502466715bc39e2268e78a))
- **core:** Keep performance checks strict and lazy ([be02c9d](https://github.com/ChristopherVR/ooxml/commit/be02c9dfbc477e7b01f877d06707b942989cf34c))
- **ui:** Invalidate reused output when source details change ([b8a0ab2](https://github.com/ChristopherVR/ooxml/commit/b8a0ab26f9756cf1512d41a4da5077c22307268d))
- **pptx:** Render picture backgrounds in PDF export ([da4401a](https://github.com/ChristopherVR/ooxml/commit/da4401a2c2dda5a9d8decd3b50d6d9b35704503f))
- **docx:** Match paragraph borders and table row geometry ([0ecec9d](https://github.com/ChristopherVR/ooxml/commit/0ecec9de3c643cc04f8554b0ef387deb598e6cd7))
- **docx:** Use the VML watermark weight and fitting ([9496825](https://github.com/ChristopherVR/ooxml/commit/9496825c9f53e87b1058a5d3eabcfd623d33791a))
- **docx:** Preserve page flow when importing PDFs ([2c07d8a](https://github.com/ChristopherVR/ooxml/commit/2c07d8a6a4f2d9553787675beaac4ab4c5a1e255))
- **docx:** Balance continuous sections with column breaks ([61b360f](https://github.com/ChristopherVR/ooxml/commit/61b360ffc4c7a1d89b9e4bead467af75da8bd5f6))
- **docx:** Keep paragraphs with widow-protected followers ([b7533f6](https://github.com/ChristopherVR/ooxml/commit/b7533f667ce11acfd323d521ace8ccd57ffafca1))
- **docx:** Retain offsets on relocated floating tables ([f09efef](https://github.com/ChristopherVR/ooxml/commit/f09efef5ccc4423041c0a73230e189d52526abc6))
- **docx:** Wrap top-and-bottom pictures at their anchors ([7acbd42](https://github.com/ChristopherVR/ooxml/commit/7acbd4283fdaae7832e1d00529067d102958918d))
- **docx:** Align minimum-height cells across mixed borders ([a46069c](https://github.com/ChristopherVR/ooxml/commit/a46069c1faeefb43a98e281b2d60da934b246b86))
- **docx:** Match Word line alignment, wrapping and list metrics ([55c4ae6](https://github.com/ChristopherVR/ooxml/commit/55c4ae6728cf75a1a9a72ca2398d22b2c8381c20))
- **docx:** Scope watermark em fitting to fitted text paths ([bafcc24](https://github.com/ChristopherVR/ooxml/commit/bafcc24fc052d7d6dbbdf91291287725c11a3921))
- **docx:** Preserve fixed nowrap widths during table autofit ([84a62bd](https://github.com/ChristopherVR/ooxml/commit/84a62bd0c982e0dd1c2e2f605759aca510327fd8))
- **docx:** Keep table rows with their paragraph chains ([d3f7ba5](https://github.com/ChristopherVR/ooxml/commit/d3f7ba521ccbe48ebb7bf7e5c068967dab1dda01))
- **docx:** Float and render absolute vml shapes ([e34df59](https://github.com/ChristopherVR/ooxml/commit/e34df5980d34e6a7eda3a283b8aa19750c57478d))
- **docx:** End balanced columns at their filled height ([b497088](https://github.com/ChristopherVR/ooxml/commit/b497088bbf28dc20365a247f5fc2ddcb1636363c))
- **pptx:** Preserve shape geometry and effects in pdf exports ([43ec7a2](https://github.com/ChristopherVR/ooxml/commit/43ec7a210d708714db0eb06dd3121c050b4f903f))
- **docx:** Merge if fields with tables in their branches ([471ec05](https://github.com/ChristopherVR/ooxml/commit/471ec050b5293cadfb653ef59e516a80c6d68dff))
- **pptx:** Match native PDF text layout and symbol bullets ([91bfcc2](https://github.com/ChristopherVR/ooxml/commit/91bfcc2928f53eca5e5597f1103fa19086386dea))
- **pdf:** Reuse the transform cursor for pattern fills ([6f15aff](https://github.com/ChristopherVR/ooxml/commit/6f15affde964dbbef154ceb83643b3b46b63be60))
- **pptx:** Retain chart formatting and axes in pdf export ([1020c60](https://github.com/ChristopherVR/ooxml/commit/1020c6064cb16134e67b9affb08a4122d267ba21))
- **pptx:** Narrow chart label and pdf fixture values ([78dee1a](https://github.com/ChristopherVR/ooxml/commit/78dee1a1570473ee77aa2a1b5077ad0c280f1a5b))
- **pptx:** Preserve legacy combination chart saves ([9aefc6b](https://github.com/ChristopherVR/ooxml/commit/9aefc6bdfc446c44d35be1dc4e437115422e6804))
- **pptx:** Retain the existing chart label format projection ([ec75d45](https://github.com/ChristopherVR/ooxml/commit/ec75d45bac5959b4f20c718fa2cee0b34f24d1d6))
- **pptx:** Preserve chart area source metadata ([cb626bb](https://github.com/ChristopherVR/ooxml/commit/cb626bbc30204360a342a32dfe3b7d5f770d9144))
- **opc:** Refuse zip packages that repeat a part name ([458823f](https://github.com/ChristopherVR/ooxml/commit/458823f14cc957a678e7096510297805b23ab551))
- **pdf:** Bound the form XObject runs and tokens of one page ([eb79f07](https://github.com/ChristopherVR/ooxml/commit/eb79f077cf5420fb6417d453b1a3601eee560ae5))
- **docx:** Cap w:gridSpan so a cell cannot span billions of columns ([5e6f902](https://github.com/ChristopherVR/ooxml/commit/5e6f902192dd3d3cf3270c1c4f36b77f7b68f2c2))
- **pdf:** Reject cross-reference streams that count entries from nothing ([28a0a68](https://github.com/ChristopherVR/ooxml/commit/28a0a68e115263eff0869b8c8d0c8f0f49765856))
- **pdf:** Budget the codes all CMap ranges of one font may expand to ([f84688d](https://github.com/ChristopherVR/ooxml/commit/f84688dbb2b54e796dbf8c91f99db0c70da48930))
- **pdf:** Budget the CIDs all /W ranges of one CID font may assign ([422a032](https://github.com/ChristopherVR/ooxml/commit/422a032d477e1fd5c249387cf15193646a9a1cbc))
- **opc:** Detect repeated part names from the entries the reader built ([c1cb2b9](https://github.com/ChristopherVR/ooxml/commit/c1cb2b90160ae77621ef03d9c713b246e4657634))
- **opc:** Import the odd zip fixture in the zip-names corpus case ([50bab05](https://github.com/ChristopherVR/ooxml/commit/50bab05755191982b75489abbd025ca83dea9cc6))
- **pdf:** Share font, CMap and content budgets across a document ([c7e5e9e](https://github.com/ChristopherVR/ooxml/commit/c7e5e9e4bac44c6effaa6570b76a5364016fafe4))
- **pptx:** Keep notes print font and colour inside their CSS value ([15a4199](https://github.com/ChristopherVR/ooxml/commit/15a41995eb40bd1153726ad57f9ed3152f69ad5e))
- **xlsx:** Quote workbook font names in clipboard HTML and CSS stacks ([b724284](https://github.com/ChristopherVR/ooxml/commit/b724284b1a4e44b4417d19bcb26633a715a0a89e))
- **ui:** Quote font names that are not CSS identifiers, add corpus cases ([00d23d5](https://github.com/ChristopherVR/ooxml/commit/00d23d5a085e665f998a0e02ccacdb4c3a3660ec))
- **collab:** Bound inbound awareness updates in the transport provider ([8e1ee48](https://github.com/ChristopherVR/ooxml/commit/8e1ee4826e0936f4d2475c9978091a8005b92b0a))
- **collab:** Scan awareness messages of y-websocket providers too ([8d17a50](https://github.com/ChristopherVR/ooxml/commit/8d17a507c9932d26a3533ab81604638bde3f4661))
- **collab:** Budget awareness by the clock table, report external drops ([8c32642](https://github.com/ChristopherVR/ooxml/commit/8c3264258cf98fb2690939904b64c1d0e25129e8))
- **xlsx:** Keep sheet data cache in write order and bound the memo ([bbe4555](https://github.com/ChristopherVR/ooxml/commit/bbe45553fd63a815339a4e49d888a12847f39d7c))
- **opc:** Read zip directory fields as JSZip does ([4b4a07a](https://github.com/ChristopherVR/ooxml/commit/4b4a07a27a9fbf72760c78b9be84bb6201c214d3))
- **xlsx:** Replay cached strings in first-use order ([ca24335](https://github.com/ChristopherVR/ooxml/commit/ca24335a6ff8eb70a784605a067706d29504570e))
- **docx:** Make wide table layout follow cells, not grid columns ([3799a66](https://github.com/ChristopherVR/ooxml/commit/3799a668877d8ac94c719410e2ac1a8f484889c3))
- **docx:** Keep ordinary table output and API after wide grid fix ([9a5ab01](https://github.com/ChristopherVR/ooxml/commit/9a5ab01fb31429567b1d298a7df7742ed4321ebb))
- **opc:** Report case-colliding zip names in header inspection ([e6ad765](https://github.com/ChristopherVR/ooxml/commit/e6ad765b586114548d51cb32cbb8d83a9f77d4d8))
- **pdf:** Bound shading functions and read tiling patterns once ([61fde66](https://github.com/ChristopherVR/ooxml/commit/61fde660fc81357ffc146416dbebcdc1d5d2c512))
- **pdf:** Decode a page's image once and budget picture work ([af47b9a](https://github.com/ChristopherVR/ooxml/commit/af47b9ac0454c7b05ee2da5501cf7109cae850ff))
- **pdf:** Fix the LZW table at 4096 entries and cap a page's spans ([4388c4f](https://github.com/ChristopherVR/ooxml/commit/4388c4f55f59bc48494aba5f6357a145a43641f9))
- **pdf:** Bound shared shading functions and keep decoded pictures once ([86e5ba7](https://github.com/ChristopherVR/ooxml/commit/86e5ba76c0f01f578fef4562981e6670eab2e3c9))
- **pdf:** Charge picture reuse, keep page refusals out of the cache ([e74e58e](https://github.com/ChristopherVR/ooxml/commit/e74e58e6a6bdea337b45052fdd7a432fb4cec9f2))
- **pdf:** Charge corrupt images by work, normalise DCT, charge kept once ([6e726f2](https://github.com/ChristopherVR/ooxml/commit/6e726f2b8fdabdcc4c69fd4a2f5c9cc00f25a295))
- **pdf:** Charge picture conversion and encode up front ([70fc4a4](https://github.com/ChristopherVR/ooxml/commit/70fc4a444cfd4784b09b03955a5ca7fbb2ef3371))
- **deps:** Bump ole2 to 0.14.2 for legacy reader bounds ([8966a49](https://github.com/ChristopherVR/ooxml/commit/8966a49275be5d5ee21c029c152c44478544fb84))
- **visio:** Recalculate cells that read other pages or the document ([006da9b](https://github.com/ChristopherVR/ooxml/commit/006da9be8df1618e59d3b59c2256e37424c3446d))
- **visio:** Follow sheet formulas and bound cross-page scans ([ab61ae3](https://github.com/ChristopherVR/ooxml/commit/ab61ae325542ddf647390de11d94e4fab105699e))
- **visio:** Flag unprovable readers on pages that join a recalculation ([35d63b5](https://github.com/ChristopherVR/ooxml/commit/35d63b514067e2236c813e404d75ea37d139e537))
- **visio:** Treat reader pages like edited pages in recalculation ([8d1500b](https://github.com/ChristopherVR/ooxml/commit/8d1500b421180f7772fea86203f6607a0d3c4272))
- **docx:** Retain hidden borders on following shaded paragraphs ([6cd2336](https://github.com/ChristopherVR/ooxml/commit/6cd23364b0b0b18d25ddbe21e183be86e8a2c334))
- **xlsx:** Use print font metrics for Calc chart titles ([41229b2](https://github.com/ChristopherVR/ooxml/commit/41229b2c64d6720c38b260b13b98d9524225dc97))
- **xlsx:** Convert Calc default widths with the authored digit advance ([27ffa76](https://github.com/ChristopherVR/ooxml/commit/27ffa767bee7d7e627be54865b52d89ab25e136c))
- **docx:** Place kerned PDF text on the Word device grid ([850001b](https://github.com/ChristopherVR/ooxml/commit/850001b193f3359a2aa96f32b53f4998ae09e1b1))
- **xlsx:** Use Calc multiline baselines for explicit line breaks ([1e10433](https://github.com/ChristopherVR/ooxml/commit/1e10433d76477f62b9f1f6748695f642495e7e30))
- **docx:** Align PDF text origins at formatting boundaries ([5903dce](https://github.com/ChristopherVR/ooxml/commit/5903dce660311d3895b67b69b41cd05bfeb8a9e3))
- **xlsx:** Remeasure short automatic rows in Calc PDFs ([b41086f](https://github.com/ChristopherVR/ooxml/commit/b41086f4d971e378450ac42e4f9b4bc24b9c32b4))
- **docx:** Match Word PDF document colour precision ([24fd5e6](https://github.com/ChristopherVR/ooxml/commit/24fd5e6eb23167be95c0fc406a24d1ab75a0b7fb))
- **docx:** Join adjacent PDF underlines with matching strokes ([edbb5f1](https://github.com/ChristopherVR/ooxml/commit/edbb5f1634da89e536a4f026c57fbb2376676844))
- **xlsx:** Round Calc drawing font heights on the print grid ([52eb832](https://github.com/ChristopherVR/ooxml/commit/52eb8329df19351d1185417e9cc76c4a8c45c70c))
- **docx:** Preserve editing session boundaries in PDF text ([7224656](https://github.com/ChristopherVR/ooxml/commit/722465666cd094e3330263e65838d9311579b7df))
- **xlsx:** Match Calc worksheet defaults and text decorations ([b7e3e01](https://github.com/ChristopherVR/ooxml/commit/b7e3e0165c5ef2f2fdf683bbbcd0145e20f269c8))
- **visio:** Drop an unused type import that failed lint ([f2f9df5](https://github.com/ChristopherVR/ooxml/commit/f2f9df56abd98a7b12ac267f0ccf1ee47dc4d02c))
- **visio:** Recalculate sheet formulas and scan over-long ones ([bccc335](https://github.com/ChristopherVR/ooxml/commit/bccc335e2ae83ef9875d0a36fa6ef5cfd124aae2))
- **visio:** Leave unreached page sheet formulas out of preflights ([ecf06ed](https://github.com/ChristopherVR/ooxml/commit/ecf06ed5875aba5773f6b9b013648802c3a7f080))
- **xlsx:** Retain fixed picture sizes in Calc PDFs ([a17b7a2](https://github.com/ChristopherVR/ooxml/commit/a17b7a2201bae5ee0bc0bb7528fcbda75616c0c7))
- **docx:** Apply legacy table indents without a saved mode ([347fde2](https://github.com/ChristopherVR/ooxml/commit/347fde27a6924ce1189c756da9759d67cb844a16))
- **docx:** Include cell margins in Word table row minimums ([e3c5982](https://github.com/ChristopherVR/ooxml/commit/e3c5982a5b6b1aaa4d547934c0633e5ce963f81c))
- **xlsx:** Paint Calc data bar gradients on the device grid ([4bc21c0](https://github.com/ChristopherVR/ooxml/commit/4bc21c05ff846b7064b31bd752e7dd8f6b4a6c48))
- **xlsx:** Render conditional icons in Calc PDFs ([382404a](https://github.com/ChristopherVR/ooxml/commit/382404ae63474319a7f41707d52ba15b6e42f633))
- **docx:** Align legacy table text inside solid borders ([ea570f1](https://github.com/ChristopherVR/ooxml/commit/ea570f13a01b4718a68bc29cd02b17d2cce69f1c))
- **docx:** Snap solid table borders to the Word PDF grid ([2c12197](https://github.com/ChristopherVR/ooxml/commit/2c12197cc47d17a16f3a1a5be1732962a19ee26c))
- **xlsx:** Resolve authored Calc rich text fonts independently ([7e504b2](https://github.com/ChristopherVR/ooxml/commit/7e504b23952bb9b212b38d2861136e0fb7b0cd19))
- **docx:** Avoid a blank page before leading paragraph breaks ([0da82ea](https://github.com/ChristopherVR/ooxml/commit/0da82ea88548dd98d885bbb0e6c6cc42f0564c5a))
- **chart:** Align Calc column chart labels and legend keys ([e03d0db](https://github.com/ChristopherVR/ooxml/commit/e03d0db3ca785de823875997e5d4d2a899ba2669))
- **docx:** Share terminal page breaks with section boundaries ([05210f6](https://github.com/ChristopherVR/ooxml/commit/05210f6e34c34f7eb08b3154e3ead3554b5b8eab))
- **xlsx:** Draw Calc group box borders around their captions ([9d8be42](https://github.com/ChristopherVR/ooxml/commit/9d8be42db82f58858bc125e3ae10f8c35e222e27))
- **docx:** Match Word solid table border joins ([646428e](https://github.com/ChristopherVR/ooxml/commit/646428ed9582216ada500307e5299e224121be1d))
- **opc:** Keep helpers the SmartArt entry bundle used out of lazy init ([575b742](https://github.com/ChristopherVR/ooxml/commit/575b742859aa97bc8db8515ec3648e5c756803cd))
- **visio:** Refuse edits that a page or document sheet formula reads ([ae26925](https://github.com/ChristopherVR/ooxml/commit/ae269252119cb8e48bda423bb683346073fd7763))
- **visio:** Check sheet formulas on every instance and data edit path ([992692d](https://github.com/ChristopherVR/ooxml/commit/992692db1fab249aafd8640986a92e0c654aa936))
- **docx:** Paint Word table bottom joins in native order ([751c3ff](https://github.com/ChristopherVR/ooxml/commit/751c3ffe8cd0125d7db4acbb86f85319fe96a7be))
- **xlsx:** Match Calc shape text insets and kerning ([61f1ab9](https://github.com/ChristopherVR/ooxml/commit/61f1ab93e7e7e96d4a8380da4b0b7cda91764969))
- **visio:** Refuse instance edits that another page's formulas read ([900a3fa](https://github.com/ChristopherVR/ooxml/commit/900a3fabdacf1e42727bc8c75be6d47e08fee3bd))
- **xlsx:** Align Calc list and range controls to print pixels ([42caa47](https://github.com/ChristopherVR/ooxml/commit/42caa4704dcf3a6a8da7aff5f3bb6fc7d650785d))
- **visio:** Refuse computed cross-page reads and find escaped qualifiers ([15da0ae](https://github.com/ChristopherVR/ooxml/commit/15da0aed8a64d5a90066942f147174fda8f207fb))
- **docx:** Skip empty merged cell marks in numbering ([fac870d](https://github.com/ChristopherVR/ooxml/commit/fac870dddb8cf873b969ceb792a74df1e0c535de))
- **chart:** Match Calc bubble axes and extended label advances ([51e32a3](https://github.com/ChristopherVR/ooxml/commit/51e32a33a8849de095d8720fa9fb334289149053))
- **docx:** Ignore empty paragraph indents in table AutoFit ([1e4aed8](https://github.com/ChristopherVR/ooxml/commit/1e4aed86130dcd7ba24c8da95159b683ec178fea))
- **docx:** Keep paragraph spacing with split table rows ([924f56a](https://github.com/ChristopherVR/ooxml/commit/924f56a812c5ffa3ea0c9df4929dd2c015f38d22))
- **xlsx:** Match Calc header and footer text placement ([63b6281](https://github.com/ChristopherVR/ooxml/commit/63b62817f9bc605d0434846e21b410519f9aaa0b))
- **xlsx:** Quantize Calc shape anchors after axis rotation ([e59f90b](https://github.com/ChristopherVR/ooxml/commit/e59f90bd7f58f392dbe2cf23ecb9ef856a9f8a5a))
- **docx:** Preserve Word PDF text line boundaries ([5f9188c](https://github.com/ChristopherVR/ooxml/commit/5f9188cff8fe691c6dd6e880427eb01745ea2589))
- **xlsx:** Use physical crop dimensions for Calc PNGs ([2c3c40d](https://github.com/ChristopherVR/ooxml/commit/2c3c40d8a42b95c8f7dffc1213b0270498152943))
- **docx:** Keep horizontal anchors on paginated floating tables ([8efbace](https://github.com/ChristopherVR/ooxml/commit/8efbace5d0c5c504e4f533585330e1eb3eed16e2))
- **chart:** Align Calc extended value labels and legends ([acab516](https://github.com/ChristopherVR/ooxml/commit/acab516f635b9ab90987954bfe0ced17aeced4d0))
- **docx:** Retain the first floating table fragment above the margin ([62f6dce](https://github.com/ChristopherVR/ooxml/commit/62f6dceb644ea5e67f1c3e33f94602120d54a96f))
- **docx:** Keep consistent grid widths under no-wrap merged cells ([2c9a9d1](https://github.com/ChristopherVR/ooxml/commit/2c9a9d18d4f9ef67ad370d8c56a41559fe075830))
- **docx:** Preserve Word paper geometry for fractional twips ([7869c33](https://github.com/ChristopherVR/ooxml/commit/7869c3353518cb543edd522da922d984f146c4b6))
- **docx:** Estimate full and half em East Asian advances ([cb1adff](https://github.com/ChristopherVR/ooxml/commit/cb1adff8a557fa199fcfe5519c18884de54ffded))
- **docx:** Use Office advances for fontless PDF wrapping ([43b9cd7](https://github.com/ChristopherVR/ooxml/commit/43b9cd756ffe9d8fc2ab2ed521f04e498d320620))
- **xlsx:** Preserve Calc SmartArt print font proportions ([21d1907](https://github.com/ChristopherVR/ooxml/commit/21d19076c09e17ce45296db9be3371c218e881ea))
- **docx:** Apply Word spacing when paragraph defaults are omitted ([50374eb](https://github.com/ChristopherVR/ooxml/commit/50374ebe98d5fcd2fb2a87229df3813545663aae))
- **xlsx:** Preserve Calc glyph advances after authored line breaks ([521df3f](https://github.com/ChristopherVR/ooxml/commit/521df3f3a433c0a865cdb3aac67171fdeae6e797))
- **docx:** Round alignment widths within Word table cells ([b87b31f](https://github.com/ChristopherVR/ooxml/commit/b87b31f8530449a12ed73a13cd4ccc1ee007ab4d))
- **docx:** Keep table rows and paragraph chains together ([595dc0e](https://github.com/ChristopherVR/ooxml/commit/595dc0e066ff61e2d1a0ef71c9f5d4772c7f420e))
- **pptx:** Preserve chart and shape layout in pdf export ([d28cc0b](https://github.com/ChristopherVR/ooxml/commit/d28cc0ba2c8154dd1a4bb510d52857e6f8aed6a3))
- **docx:** Retain run sessions when rejecting formatting ([b1dd03c](https://github.com/ChristopherVR/ooxml/commit/b1dd03c0ff6edcd49d0099d628772d304dc34670))

### Performance

- **docx:** Defer writable XML and reuse package drawing ids ([65c5be0](https://github.com/ChristopherVR/ooxml/commit/65c5be0d9143c7c8eb09e32ac7711a6f3c1e3965))
- **xlsx:** Reduce work in number and conditional formatting ([817fcb2](https://github.com/ChristopherVR/ooxml/commit/817fcb26e613db1f1a539901c37cfe8e71e3155e))
- **pptx:** Avoid repeat parsing of SmartArt parts ([5e4f759](https://github.com/ChristopherVR/ooxml/commit/5e4f759a0f90c1da6ca060102fc7bbdb7fc03ef0))
- **core:** Share PowerPoint and Teams bundle entry points ([bcd7812](https://github.com/ChristopherVR/ooxml/commit/bcd78128035d37d3582e003328e1eb1a34ce0a17))
- **xlsx:** Read canonical scalar rows without XML nodes ([487c728](https://github.com/ChristopherVR/ooxml/commit/487c728d7b7a120aab4b214c8f321d6537bcd3ba))
- **xlsx:** Reuse the scalar row number from the cell tag ([5ff5201](https://github.com/ChristopherVR/ooxml/commit/5ff5201a162405c6c6bca4289d225306afd55b39))
- **xlsx:** Reuse unchanged scalar sheet data on save ([113fddf](https://github.com/ChristopherVR/ooxml/commit/113fddf5c56863f24e620c94aba26a812106d1a2))
- **pptx:** Reuse load-time structural checks on save ([64fd6db](https://github.com/ChristopherVR/ooxml/commit/64fd6db2c689c1b3360858002404955838c5624b))
- **pptx:** Share slide fingerprints within a pass ([92146b5](https://github.com/ChristopherVR/ooxml/commit/92146b5403d575e10335680674d405e51b38a378))
- **pptx:** Reuse slide text and relationship summaries ([86e0b75](https://github.com/ChristopherVR/ooxml/commit/86e0b75d4ef8f0689a732143101dda6462bec411))
- **visio:** Validate page rewrites without reopening the zip ([0702e0a](https://github.com/ChristopherVR/ooxml/commit/0702e0a22f2d5a9e15cd27dd7e5ae48861c223fe))
- **visio:** Parse read-only drawing parts with lite xml ([c4902bf](https://github.com/ChristopherVR/ooxml/commit/c4902bf4f0d8d6d0cc70e00a7d513fd6c9fb73b1))
- **pdf:** Reuse resource ids and adjoining text objects ([028e84e](https://github.com/ChristopherVR/ooxml/commit/028e84e1283749daec3bb7196a07062699406608))
- **docx:** Reuse text save state and source validation ([b7f4ba2](https://github.com/ChristopherVR/ooxml/commit/b7f4ba2226a01a2c6401c91b8607e9357a85cb9a))
- **visio:** Remove redundant xml whitespace reserialization ([01bec06](https://github.com/ChristopherVR/ooxml/commit/01bec069226ea5136878890791f3546a9f9fac79))
- **visio:** Reduce connector route scoring allocations ([4e48c32](https://github.com/ChristopherVR/ooxml/commit/4e48c3218f781aec474fdfe0155b3e03d6346cd4))
- **visio:** Scope formatting formula indexing to its page ([6afe7e3](https://github.com/ChristopherVR/ooxml/commit/6afe7e3547d914223ca51427d6cbaefbf9cce09f))
- **visio:** Limit text size reads to their target pages ([4ace4a3](https://github.com/ChristopherVR/ooxml/commit/4ace4a32f6e51fdb0f9a0b0b71eda9633f2e58b6))
- **visio:** Keep editor code out of the parse worker ([34653bb](https://github.com/ChristopherVR/ooxml/commit/34653bbfbe75450a0078b7df25d3848182ac5b1e))
- **pdf:** Format coordinates without regular expressions ([28e1206](https://github.com/ChristopherVR/ooxml/commit/28e1206bf16f0493f278485aeaaa5973f32d4bb5))
- **xml:** Cache xmldom end-tag regexes and add a flat descendant walk ([7d27568](https://github.com/ChristopherVR/ooxml/commit/7d27568a99ab4953a63a7299c73a8f5bc576da63))
- **docx:** Walk the source DOM once to reserve drawing ids ([0d8d943](https://github.com/ChristopherVR/ooxml/commit/0d8d94301c9e1820156a5183912f0e5026359261))
- **pptx:** Read media duration from an archive prefix at load ([98563a1](https://github.com/ChristopherVR/ooxml/commit/98563a132323390f579a0992cd82333ce3c477f6))
- **pptx:** Build alternate content paths only when reporting ([2dcfdd4](https://github.com/ChristopherVR/ooxml/commit/2dcfdd490961ac3f69d13761bafbb5984093ca09))
- **pptx:** Defer moov-after-mdat media to the whole-part read ([0a9a401](https://github.com/ChristopherVR/ooxml/commit/0a9a401a2b7dd783049ff5f5b64c5c76ea8d0a91))
- **xlsx:** Reuse cached sheet data for sheets with plain text cells ([da0fdd7](https://github.com/ChristopherVR/ooxml/commit/da0fdd760de6cd7c6ebb26146f22f2e01cb0d2f5))
- **xlsx:** Copy compressed parts that did not change on re-save ([ff7add7](https://github.com/ChristopherVR/ooxml/commit/ff7add744583a899b6111b91a43f5127b4de182f))
- **xlsx:** Compute conditional-format statistics lazily ([e556c9b](https://github.com/ChristopherVR/ooxml/commit/e556c9be023566bb3d6057df13d95a773fb94063))
- **xlsx:** Format whole General numbers without digit arithmetic ([9e87e37](https://github.com/ChristopherVR/ooxml/commit/9e87e3737a6665033da0ccfa941ba5144f3ddc56))
- **visio:** Index only edited pages when recalculating an edit ([3ac7d44](https://github.com/ChristopherVR/ooxml/commit/3ac7d449dc817c102d4ecce6259430bc50911617))
- **core:** Share geometry presets and SmartArt across ESM bundles ([1412519](https://github.com/ChristopherVR/ooxml/commit/141251926e8c22115e2fd9cdeb3b0dd1b1b8cb2a))
- **core:** Share SmartArt deep imports and count shared areas in budgets ([5b62558](https://github.com/ChristopherVR/ooxml/commit/5b62558fe3405468bf55702b6696b7244b903739))
- **diagram:** Redirect SmartArt entry only from pptx builds ([25fdc71](https://github.com/ChristopherVR/ooxml/commit/25fdc71db61635605dd86ef224268e8c6c9618a5))
- **xlsx:** Share workbook code with pdf export ([54ef0f7](https://github.com/ChristopherVR/ooxml/commit/54ef0f7bbd4c90fe9033914681adfa327035edc8))
- **pdf:** Simplify embedded font ordering ([884342b](https://github.com/ChristopherVR/ooxml/commit/884342b089163d4210773716e17c9335d3645173))
- **ci:** Set the excel pdf budget from the shared bundle ([3ea9075](https://github.com/ChristopherVR/ooxml/commit/3ea9075f04cd101c0ba14a86e0172d357b05a014))

### Refactor

- **visio:** Reuse forEachDescendantNS in edit scope and index ([5c33589](https://github.com/ChristopherVR/ooxml/commit/5c33589ec9afbcac21660135be88adb562b52aeb))
- **opc:** Move media duration prefix readers out of pptx ([4c59b9e](https://github.com/ChristopherVR/ooxml/commit/4c59b9e76b4e6983b784148c7edcb06479cf2f8a))

### Testing

- **docx:** Assert the measured legacy group outline width ([41df38f](https://github.com/ChristopherVR/ooxml/commit/41df38fb47b04f216a3d597f4a8a83a5f1b0b200))
- **docx:** Verify automatic and themed shape text colors ([b12fb6a](https://github.com/ChristopherVR/ooxml/commit/b12fb6a48fe1cadc95d1d30ace694fe075484462))
- **xlsx:** Count work for shared formulas and range edits ([3868ab4](https://github.com/ChristopherVR/ooxml/commit/3868ab4f8adf282d33355999f27b8b1de2b1ece1))
- **xlsx:** Use an exactly representable rounding fixture ([9dd9b97](https://github.com/ChristopherVR/ooxml/commit/9dd9b9753aabeddaeb8f4eb476e02bbb21610117))
- **docx:** Check the corrected paragraph border positions ([2706174](https://github.com/ChristopherVR/ooxml/commit/270617403ced390e7051aac458666fa0df6c1827))
- **docx:** Verify default tab advance for wide list labels ([278a2ab](https://github.com/ChristopherVR/ooxml/commit/278a2ab76111a4a1d71a6c83ee2c4be10497c570))
- **docx:** Use measured ascents in Word list comparisons ([3367b72](https://github.com/ChristopherVR/ooxml/commit/3367b72f8b3f70199c602fba647c7e578aa81388))
- **pdf:** Cover earlier export issues with their original fixtures ([416cf28](https://github.com/ChristopherVR/ooxml/commit/416cf282a655e2821bac62f46ae7c3567438488b))
- **pptx:** Load the unsized geometry fixture from an array buffer ([c7e3ba9](https://github.com/ChristopherVR/ooxml/commit/c7e3ba90ff44dfd75b57ef6fef6674de2b9a1ed0))
- **pptx:** Verify rounded corners and visible shape shadows ([ac9c60a](https://github.com/ChristopherVR/ooxml/commit/ac9c60a31d3f46b653ac8b2e501525d982d67663))
- **xml:** Assert the xmldom name check stays a plain regex ([b8277ad](https://github.com/ChristopherVR/ooxml/commit/b8277ad5f9e6f29f43b776fd7f25c92969722ddb))
- **docx:** Allow the xmldom grammar module in the pdf-export graph ([f2bc695](https://github.com/ChristopherVR/ooxml/commit/f2bc695828da5b73442cd4b02acf87e2158cf4aa))
- **opc:** Move MP3 and ISO-BMFF duration tests next to their code ([9247ab7](https://github.com/ChristopherVR/ooxml/commit/9247ab7b231b6ba6e3099a9fba0f5772dbea062c))
- **pptx:** Expect refusal of case-variant parts in signed packages ([123c160](https://github.com/ChristopherVR/ooxml/commit/123c160c3727d2196ce1aeb7cbb0c5137816f3ec))
- **pdf:** Shrink corpus cases that ran long on CI runners ([266e7e3](https://github.com/ChristopherVR/ooxml/commit/266e7e370309c9c7d288af33a371e5edd150adda))
- **docx:** Use the no-wrap flag in the merged grid fixture ([19268ee](https://github.com/ChristopherVR/ooxml/commit/19268ee1e8d511e97b04abb8673dfcd669e6a781))
- Restore the chart parity and history checks ([024a98f](https://github.com/ChristopherVR/ooxml/commit/024a98f368af88db8a28e31901e0c2d07f25607c))

## [2.9.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.9.1) - 2026-12-02

### Bug Fixes

- **docx:** Preserve PDF pagination and embedded pictures ([77bfab0](https://github.com/ChristopherVR/ooxml/commit/77bfab0c7a54f7bf6a43b6607965d27db8ca2097))

## [2.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.9.0) - 2026-12-02

### Features

- **docx:** Import rtf and opendocument text files ([b0f77b0](https://github.com/ChristopherVR/ooxml/commit/b0f77b07843bd26b1b72757e29b7c1dd801ecc81))
- **docx:** Apply w:dir and w:bdo bidi ordering in layout and PDF ([a96a7ef](https://github.com/ChristopherVR/ooxml/commit/a96a7efaef1c9a47af544263a49929990990d40d))
- **docx:** Render standalone and grouped VML text boxes in PDF export ([f0198ca](https://github.com/ChristopherVR/ooxml/commit/f0198ca9229b9dae95a3d1b1e02ed9688df97686))
- **opc:** Add headless Compress Pictures and PDF Minimum Size export ([5f332fb](https://github.com/ChristopherVR/ooxml/commit/5f332fba2c1cf7fa9c69e77fb02de9b277bc6816))
- **pptx:** Fast file thumbnails from selected slides with a ppi cap ([#537](https://github.com/ChristopherVR/ooxml/issues/537)) ([ebfffd2](https://github.com/ChristopherVR/ooxml/commit/ebfffd2f9cb5e627ffd344de21faf12aba7aa217))
- **pptx:** Bake picture color effects, expand vector charts and enrich notes PDF export ([ed6ae86](https://github.com/ChristopherVR/ooxml/commit/ed6ae861d3a4fae7fdf36934f9fb392e5f6e5006))
- **pptx:** Expand headless PDF shapes, gradients, tables, ChartEx and pictures ([#488](https://github.com/ChristopherVR/ooxml/issues/488)) ([25c6fc3](https://github.com/ChristopherVR/ooxml/commit/25c6fc33bd51094f434a9c2da652f6c599aa8acf))

### Bug Fixes

- **docx:** Map strict namespaces at the XML attribute boundary ([f513d6b](https://github.com/ChristopherVR/ooxml/commit/f513d6b94af1134b0141e10e30d73850231000cc))
- **pptx:** Validate dimensions before writing XML attributes ([b1291a8](https://github.com/ChristopherVR/ooxml/commit/b1291a88433deef44a933e5c94530070b5cd0791))
- **docx:** Render legacy pictures in headless pdf export ([cd5a796](https://github.com/ChristopherVR/ooxml/commit/cd5a796f1eae660e6857c099ec52e6c594d5fde7))
- **pptx:** Improve native PDF export fidelity ([9cc4026](https://github.com/ChristopherVR/ooxml/commit/9cc40268675d7da991af441342c322b7a35a1ab0))
- **docx:** Move hyphenated lines off the track bottom ([3828363](https://github.com/ChristopherVR/ooxml/commit/382836367e102561f177ca9d6417ee67c9eab219))
- **docx:** Render more legacy image encodings and flood fills ([529ac41](https://github.com/ChristopherVR/ooxml/commit/529ac41d1e382feecda256a3e17fd9b27b2531b1))
- **pptx:** Refine PDF charts, notes, and drawing fidelity ([b62f3dc](https://github.com/ChristopherVR/ooxml/commit/b62f3dc9c57b325a8a4d35a131323228c7a60edd))
- **docx:** Render jpeg tiffs and metafile region inversion ([eb3493b](https://github.com/ChristopherVR/ooxml/commit/eb3493b29bb4e93440dbe1fd2dd42dc90e286d86))
- **docx:** End imported nested table cells with a paragraph ([d3f76df](https://github.com/ChristopherVR/ooxml/commit/d3f76df3cc065f7c77212dc1a5667c971d39a7f4))
- **docx:** Skip native word math settings when importing rtf ([e5524e3](https://github.com/ChristopherVR/ooxml/commit/e5524e3804f76aa75a918c26d78b7345899f4882))
- **pptx:** Improve chart, text, and print PDF fidelity ([400fb12](https://github.com/ChristopherVR/ooxml/commit/400fb121e1ded6d0946f8a1c6110231874161234))
- **pptx:** Resolve drawing helpers before building ([1cbb09c](https://github.com/ChristopherVR/ooxml/commit/1cbb09ce0ebdb298d6c4346213a724be27994914))
- **docx:** Align wrapNone cell floats with vAlign and draw compound table borders ([eeb346d](https://github.com/ChristopherVR/ooxml/commit/eeb346db6294a0954b5dbf78abea3b06616b1f5b))
- **pptx:** Paint layout backgrounds in the layout gallery ([#534](https://github.com/ChristopherVR/ooxml/issues/534)) ([a89a3a1](https://github.com/ChristopherVR/ooxml/commit/a89a3a1ce0ac132472e5af8f9b729c4897debf1c))
- **opc:** Replace polynomial rels path regex in picture compression ([78b8c85](https://github.com/ChristopherVR/ooxml/commit/78b8c85a0d37d1c4e91bbace92c3352a096526cb))
- **drawingml:** Support OJPEG table reconstruction, CMYK, gray+alpha and orientation in TIFF ([cba8a88](https://github.com/ChristopherVR/ooxml/commit/cba8a8872d38ad55b7e455c3fcee6da56b7e4098))
- **xlsx:** Skip rows a table filter hides in subtotal ([#538](https://github.com/ChristopherVR/ooxml/issues/538)) ([39d5309](https://github.com/ChristopherVR/ooxml/commit/39d5309af31ca740d229667d377db8d5150cc62d))
- **xlsx:** Turn the totals row off when its row is deleted ([#539](https://github.com/ChristopherVR/ooxml/issues/539)) ([c298187](https://github.com/ChristopherVR/ooxml/commit/c2981879bd1593e3c42acbb2aa3326341c668442))
- **docx:** Keep two page breaks in a row apart ([#540](https://github.com/ChristopherVR/ooxml/issues/540)) ([654ec95](https://github.com/ChristopherVR/ooxml/commit/654ec95e62839d29aa4018347df77b024b0862a7))
- **opc:** Read relationships and overrides written with close tags ([#541](https://github.com/ChristopherVR/ooxml/issues/541)) ([5c21ad8](https://github.com/ChristopherVR/ooxml/commit/5c21ad88ea559aba6766cb343d24b1f3b39b1ce5))
- **xlsx:** Let a whole-column rule through the insert guard ([#542](https://github.com/ChristopherVR/ooxml/issues/542)) ([83a9f9b](https://github.com/ChristopherVR/ooxml/commit/83a9f9bcf395b40fa5e86cc6c8ab6511bf7d934f))
- **pptx:** Keep a nested group intact when a scaled group is saved ([#543](https://github.com/ChristopherVR/ooxml/issues/543)) ([009eeac](https://github.com/ChristopherVR/ooxml/commit/009eeac24737673431d7d0d42b9eb74149aab1ec))
- **opc:** Read utf-16 xml parts as utf-16 ([#544](https://github.com/ChristopherVR/ooxml/issues/544)) ([32eb3a7](https://github.com/ChristopherVR/ooxml/commit/32eb3a779b953e67e1a077cdea31c1ff3842baf8))
- **xlsx:** Keep spill and calc errors as rich error values ([#545](https://github.com/ChristopherVR/ooxml/issues/545)) ([efb8961](https://github.com/ChristopherVR/ooxml/commit/efb89612e2b4d9548fe83567e3b7ce71609c323c))
- **xlsx:** Charge vdb periods to the formula work budget ([#547](https://github.com/ChristopherVR/ooxml/issues/547)) ([1f64e99](https://github.com/ChristopherVR/ooxml/commit/1f64e9992ebfa5ea20028985ad429cb05e8f2567))
- **drawingml:** Read colour names from a file by own keys only ([#548](https://github.com/ChristopherVR/ooxml/issues/548)) ([41e2b72](https://github.com/ChristopherVR/ooxml/commit/41e2b72e17ba84f45b3e3c75d283a4acfb55bca1))
- **xlsx:** Match custom filter wildcards without backtracking ([#549](https://github.com/ChristopherVR/ooxml/issues/549)) ([195f3e6](https://github.com/ChristopherVR/ooxml/commit/195f3e6c2f11c09426f6f2adce302277b03c9333))
- **xlsx:** Give a duplicated sheet its own slicers, charts and code name ([#551](https://github.com/ChristopherVR/ooxml/issues/551)) ([c6dcc53](https://github.com/ChristopherVR/ooxml/commit/c6dcc53d983d6dbe74b1edd8c83e55ee17a4d6e3))
- **xlsx:** List every row and value in the autofilter checklist ([#552](https://github.com/ChristopherVR/ooxml/issues/552)) ([92250d7](https://github.com/ChristopherVR/ooxml/commit/92250d77d84ad04caecb5b5fad35740570312c03))
- **xlsx:** Never give a new sheet the id of a deleted one ([#553](https://github.com/ChristopherVR/ooxml/issues/553)) ([7097231](https://github.com/ChristopherVR/ooxml/commit/709723196b945ebd04f41f40bcea06740012b627))
- **pptx:** Strip mc:Fallback blocks in linear time on save ([#554](https://github.com/ChristopherVR/ooxml/issues/554)) ([ec7b59b](https://github.com/ChristopherVR/ooxml/commit/ec7b59b5ad9f0737b9c9c226e2c5df41ea967822))
- **xlsx:** Rebase conditional formats on clear all and clear formats ([#555](https://github.com/ChristopherVR/ooxml/issues/555)) ([9ca9f21](https://github.com/ChristopherVR/ooxml/commit/9ca9f214fceeb0b211b4a95b7901047fb0a2e91a))
- **xlsx:** Bound postfix percent and invoke chains in a formula ([#556](https://github.com/ChristopherVR/ooxml/issues/556)) ([b12a1d4](https://github.com/ChristopherVR/ooxml/commit/b12a1d468cd1e3868a9b7c641357c32938f3b369))
- **xlsx:** Move edit ranges, cell watches, smart tags and ignored errors ([#557](https://github.com/ChristopherVR/ooxml/issues/557)) ([cb7a3c7](https://github.com/ChristopherVR/ooxml/commit/cb7a3c74d4bf25a391cb464067473148c1accbf5))
- **xlsx:** Make short sumif and lookup ranges depend on what they read ([#558](https://github.com/ChristopherVR/ooxml/issues/558)) ([184560a](https://github.com/ChristopherVR/ooxml/commit/184560aa835f40ebea62c7e563d8508e86c7b7b2))
- **docx:** Make tracked insertion and deletion marks not inclusive ([#559](https://github.com/ChristopherVR/ooxml/issues/559)) ([fa2d954](https://github.com/ChristopherVR/ooxml/commit/fa2d9544a0a77e8941f266e2f28ea33e9f1eb258))
- **xlsx:** Read root namespaces as the dom parser reads them ([#561](https://github.com/ChristopherVR/ooxml/issues/561)) ([3e312dd](https://github.com/ChristopherVR/ooxml/commit/3e312dda099c35261a7e12b770c3a2a2774db15b))
- **xlsx:** Read file-supplied names from own properties only ([#562](https://github.com/ChristopherVR/ooxml/issues/562)) ([8a2dec9](https://github.com/ChristopherVR/ooxml/commit/8a2dec9ef366aece84612d4b7141d2e5b4a70de5))
- **docx:** Expand headless PDF TIFF, BMP, CMYK JPEG and Adam7 PNG support ([#523](https://github.com/ChristopherVR/ooxml/issues/523)) ([342a1e2](https://github.com/ChristopherVR/ooxml/commit/342a1e253fba3c3ffd2693571a641e00e3fc4fdc))
- **docx:** Read file-supplied names from own properties only ([#563](https://github.com/ChristopherVR/ooxml/issues/563)) ([6dc62d7](https://github.com/ChristopherVR/ooxml/commit/6dc62d7657e7c87b5c2c05f54dd146ded082fc9d))
- Resolve gradient ReDoS, cookie advisory, and CI failures ([b9e8836](https://github.com/ChristopherVR/ooxml/commit/b9e883638f7a5a3e6b6d40596faa79eb31bf9edc))
- **docx,ui:** Preserve grouped text box formatting and vertical anchor in layout and PDF export ([0e24082](https://github.com/ChristopherVR/ooxml/commit/0e2408270ac58dd94b97cdbf18ebc742f32c438e))
- **docx:** Respect widow control and page overflow across continuous multi-column section bands ([80f878c](https://github.com/ChristopherVR/ooxml/commit/80f878c349c9c94147d73126737d6b3cd0b84092))
- **docx:** Improve PDF import margins, line pitch, tab stops, pictures, highlights, borders and lists ([8dfabc5](https://github.com/ChristopherVR/ooxml/commit/8dfabc55c3b9fb05048631e608e8447a66b84913))
- **docx,pdf:** Fix PDF import page breaks, paragraph shading, font family names, and margins ([28eef42](https://github.com/ChristopherVR/ooxml/commit/28eef4229c564ff4d3d6902318634858befd16f1))
- **docx:** Align PDF export layout, styles, tables, lists, and floats with Word ([67bfd65](https://github.com/ChristopherVR/ooxml/commit/67bfd65fd2d0b976ab7f06b4cf84a1af905f13a0))
- **docx:** Increase PDF import right-margin cushion ([#570](https://github.com/ChristopherVR/ooxml/issues/570)) and add issue reproducer fixtures ([91b60be](https://github.com/ChristopherVR/ooxml/commit/91b60beb4c9097502b5f981ff162b75b631e8448))
- **docx:** Keep table cell paragraphs together across pages ([f04e5dc](https://github.com/ChristopherVR/ooxml/commit/f04e5dce4788399b867522c4219a9411690bd2bc))
- **docx:** Preserve PDF import layout and clause numbering ([de8591a](https://github.com/ChristopherVR/ooxml/commit/de8591a5d043647b5d3f0f2bba14d7d11574f91d))

### Performance

- **pdf:** Add palette/16-bit PNG passthrough, native zlib, chunked output, and hot-spot caching ([ec3c437](https://github.com/ChristopherVR/ooxml/commit/ec3c437228cff335c932635c6b55e1b5a201f6f1))
- **xlsx:** Look each custom-list sort value up once per sort ([#560](https://github.com/ChristopherVR/ooxml/issues/560)) ([45ba98e](https://github.com/ChristopherVR/ooxml/commit/45ba98e5e47c56a962f9174788c55d29b633ce15))
- **xlsx:** Count working days a week at a time ([#546](https://github.com/ChristopherVR/ooxml/issues/546)) ([f9daece](https://github.com/ChristopherVR/ooxml/commit/f9daeceba3e367dc5b12e1bf06696272d6c24689))
- **opc,ui:** Wire incremental ZIP saves for Word, PowerPoint and Visio and decouple UI gradient imports ([96c6768](https://github.com/ChristopherVR/ooxml/commit/96c67685dd2561a255baa68797e5a535979eb904))

### Documentation

- Remove obsolete audits and unify guides ([7108708](https://github.com/ChristopherVR/ooxml/commit/7108708fe52d7315a30f72d5c6ea4703becdf389))

### Testing

- **docx:** Add newly attached closed-issue fixtures (#565-#607) ([2d51c87](https://github.com/ChristopherVR/ooxml/commit/2d51c8783fe4bf0ceba040468268bbb5ab95bbe4))

### Styling

- Format opc package and docx compound bands fixture ([5afab77](https://github.com/ChristopherVR/ooxml/commit/5afab776cf8604469a6d71273b42f2ccb1c0147d))

### Chores

- **scripts:** Group flat scripts into subdirectories and remove redundant mobile check ([75d7aea](https://github.com/ChristopherVR/ooxml/commit/75d7aea4c42b344e30b825e1678c7c37ec97e02a))

## [2.8.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.8.1) - 2026-12-01

### Bug Fixes

- **docx:** Paint cached linked EMF previews in PDFs ([31643fb](https://github.com/ChristopherVR/ooxml/commit/31643fbb691756746e144f437292c3b073750e35))
- **xlsx:** Preserve automatic-axis breaks and PDF cell overflow ([88fc451](https://github.com/ChristopherVR/ooxml/commit/88fc451f2ae5c1501654d8810579ba60c9bc27ad))
- **pptx:** Resolve PDF text fields and slide bookmarks ([f7127bc](https://github.com/ChristopherVR/ooxml/commit/f7127bcbf67504851d332ff98dea88956289ee94))
- **docx:** Render aligned PNG bitmaps embedded in EMF ([9bf8770](https://github.com/ChristopherVR/ooxml/commit/9bf8770de32f377ee37d680c89aae9e63980748b))
- **pptx:** Load archive pictures during PDF export ([41f3b11](https://github.com/ChristopherVR/ooxml/commit/41f3b11f18199d46e1ac8aa5033b3f036a1d13d1))
- **pptx:** Report invalid picture parts as PDF omissions ([3b3318a](https://github.com/ChristopherVR/ooxml/commit/3b3318a66dd952bd8194bc754883f438418f70e5))
- **pptx:** Retain chart labels in headless pdf export ([ea8bd27](https://github.com/ChristopherVR/ooxml/commit/ea8bd27b32d99a2c7d09c9f1d6e516275f3cb99f))
- **pdf:** Preserve cropped SVG picture viewports ([31450f7](https://github.com/ChristopherVR/ooxml/commit/31450f7e74389413b84a78be7d2f1eafe48e5f8a))
- **pptx:** Preserve native font sizes in PDF exports ([bfd7977](https://github.com/ChristopherVR/ooxml/commit/bfd797761fa6e0dc980bdba4bba9d0378397d8d0))
- **pptx:** Render solid theme table bands in PDF exports ([4a792fc](https://github.com/ChristopherVR/ooxml/commit/4a792fc0d9d57502fc986122accd87390b1097aa))
- **pptx:** Load pdf styles only when needed ([0264ec3](https://github.com/ChristopherVR/ooxml/commit/0264ec3d613e306c08aa44a478eaf5b996c68c57))
- **pptx:** Share the vector PDF slide renderer across browser and Node ([f5983a5](https://github.com/ChristopherVR/ooxml/commit/f5983a5e7bb9c504d959e6ecc0e40f76b438a44b))
- **pptx:** Improve native PDF text and pie chart fidelity ([21b4e2d](https://github.com/ChristopherVR/ooxml/commit/21b4e2dcdb7b885cc52daf4ca8bf39765babc709))
- **docx:** Balance continuous sections above shared footnotes ([a00f291](https://github.com/ChristopherVR/ooxml/commit/a00f2918f5d46bd0c38a1f105ce0b4bf82de1738))
- **pptx:** Improve native PDF print and link fidelity ([11bb80f](https://github.com/ChristopherVR/ooxml/commit/11bb80f0fcdabb9ac2ad07ce083e07fa34f36ffc))
- **pptx:** Preserve complete browser text link ranges ([fd8f1c7](https://github.com/ChristopherVR/ooxml/commit/fd8f1c77bdfd9c06b0f794d3b8beb6e655f5fcd9))
- **docx:** Paint page colour in PDF exports ([33fa8d3](https://github.com/ChristopherVR/ooxml/commit/33fa8d3c8b688fdd3c4e5129c73d8e49d1110c8b))
- **docx:** Render scaled picture shadows ([fe0f91f](https://github.com/ChristopherVR/ooxml/commit/fe0f91f5a631b38430808c77bfc262877c2afbf9))
- **xlsx:** Drop the unused fast sheet data import and note it in the roadmap ([d62ef97](https://github.com/ChristopherVR/ooxml/commit/d62ef97422084a7ca273d0f5ca17368c1875f27a))
- **xlsx:** Preserve carried entries and filter recalculation ([cd5f717](https://github.com/ChristopherVR/ooxml/commit/cd5f7177a728b5550e45bb40139d29a87e12dcc1))
- **xlsx:** Preserve numeric results in criteria indexes ([5cab96c](https://github.com/ChristopherVR/ooxml/commit/5cab96c20cb04b5c4dfe79c9dac98ff42e0eea5d))
- **xlsx:** Detach stored parts from caller buffers ([4ff8a8e](https://github.com/ChristopherVR/ooxml/commit/4ff8a8ec3b00c15dd06ee8bf0f35c79f20d2e1ed))
- **docx:** Restore document loading, pagination and pdf fidelity ([aabe1f8](https://github.com/ChristopherVR/ooxml/commit/aabe1f8a81cab80b7189a3100d49fb04750f673e))
- **docx:** Stay on the working prosemirror view minor ([33c6388](https://github.com/ChristopherVR/ooxml/commit/33c638856e034f7566216f771b4d795e2e21acf7))
- **docx:** Restore the word pdf corpus baseline ([3aefd8b](https://github.com/ChristopherVR/ooxml/commit/3aefd8b3b6182e0667faa4dbd4e4afefcc68f709))

### Performance

- **core:** Add lite document parser, incremental zip writer and chart/diagram fast paths ([6ba67de](https://github.com/ChristopherVR/ooxml/commit/6ba67dea130c3d644d486bc916c4617dd93c48f5))
- **docx:** Enable incremental layout on modern documents and cut layout allocations ([162cfb7](https://github.com/ChristopherVR/ooxml/commit/162cfb705c69de49cfbc4ba160ec5ca46ed0f5bd))
- **xlsx:** Index criteria functions, skip full recalculation for filter and sort, stream sheet data ([1c39cea](https://github.com/ChristopherVR/ooxml/commit/1c39cea48a3f40b130d5440f906d5a9f334ebeef))

### Testing

- **docx:** Validate the basic pdf archive profiles ([131e87f](https://github.com/ChristopherVR/ooxml/commit/131e87fd5ffc1876e65a29f81ce6297fb15ad49c))
- **teams:** Await the peer presence update ([b0dcc1a](https://github.com/ChristopherVR/ooxml/commit/b0dcc1a76a28d76b33ff5e9f6c8152d454c21c91))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([dcc51b9](https://github.com/ChristopherVR/ooxml/commit/dcc51b9d240dab88bd7e2ec11d9fc9dd557672eb))
- **deps:** Merge the production dependency updates ([#497](https://github.com/ChristopherVR/ooxml/issues/497)) ([82c164d](https://github.com/ChristopherVR/ooxml/commit/82c164dabe4100afab89c5ca682fe5fbbd3ad0b1))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group across 1 directory with 9 updates ([586e84c](https://github.com/ChristopherVR/ooxml/commit/586e84c43ec60c5c2bc0c35e516dfd8c464e9062))
- **deps-dev:** Merge the development dependency updates ([#498](https://github.com/ChristopherVR/ooxml/issues/498)) ([f0b6ac2](https://github.com/ChristopherVR/ooxml/commit/f0b6ac206bf1f4204f6905b50fc1c4fe09a08abf))
- **deps-dev:** Bump the types group across 1 directory with 2 updates ([88ee234](https://github.com/ChristopherVR/ooxml/commit/88ee2341b052787ce76d6dad83d478c9d32e7f75))
- **deps-dev:** Merge the type definition updates ([#495](https://github.com/ChristopherVR/ooxml/issues/495)) ([7267463](https://github.com/ChristopherVR/ooxml/commit/72674639d16814fc077118506200e3a28a8ac901))

## [2.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.8.0) - 2026-11-30

### Features

- **pdf:** Add archive profiles and headless office exports ([49aa7ae](https://github.com/ChristopherVR/ooxml/commit/49aa7aef89a4d70ffdc0b62065568aa4099534d9))

### Bug Fixes

- **docx:** Split single-column footnotes in compatibility mode 15 ([7829f7b](https://github.com/ChristopherVR/ooxml/commit/7829f7bf951474f6e0965958f749f4e493ff3b9d))
- **pdf:** Cache embedded font rankings for each style ([681db3e](https://github.com/ChristopherVR/ooxml/commit/681db3eb85357d1effb0397835caee9fb15c5f1d))
- **docx:** Reuse the loaded document DOM on the first edit save ([eee6050](https://github.com/ChristopherVR/ooxml/commit/eee605093ee3936d0936d938ed0aeea91d260452))
- **pptx:** Encode angle brackets in print font styles ([575e2d6](https://github.com/ChristopherVR/ooxml/commit/575e2d6a494e90d2667d071025e3710dc8f1ce60))
- **docx:** Render automatic colours and missing PDF pictures ([31444f8](https://github.com/ChristopherVR/ooxml/commit/31444f83da6e7b85d5b0189d553a437e1ddba8bd))
- **pptx:** Preserve standalone svg placeholder markup ([9e22913](https://github.com/ChristopherVR/ooxml/commit/9e22913083e68afb003ced66dcd4ce328361e3d1))
- **xlsx:** Paginate print area scoped manual breaks ([e48db88](https://github.com/ChristopherVR/ooxml/commit/e48db882eadc4494da2df6923afbc29cf57ba996))
- **pptx:** Resolve shared xml before building ([0c043c4](https://github.com/ChristopherVR/ooxml/commit/0c043c48b940c7949449267a206d3e9c72f0b41e))

### Performance

- **core:** Optimize XML, OPC, DrawingML, color, geometry, and chart hot paths ([cc24fff](https://github.com/ChristopherVR/ooxml/commit/cc24fff4d242555ea9955281c70ae2fe70f7a9b0))
- **pptx:** Speed up deck loading, incremental saving, and slide rendering ([9714b80](https://github.com/ChristopherVR/ooxml/commit/9714b807d107945266abf6dd92687d97d2fac101))
- **xlsx:** Optimize formula recalculation, undo cloning, save/load, layout, and grid rendering ([0e17e2e](https://github.com/ChristopherVR/ooxml/commit/0e17e2e0bf879e210e21225c9767ea21157289ce))
- **visio:** Speed up line-jump routing, ShapeSheet formulas, VSDX editing/parsing, and SVG rendering ([e2af370](https://github.com/ChristopherVR/ooxml/commit/e2af3702bc9b6c46ed747b90ddd421acbb6c957c))
- **docx:** Accelerate load/save, text layout, incremental table pagination, and text measurement ([df816d1](https://github.com/ChristopherVR/ooxml/commit/df816d116bc63b992f51bfafc3a4419c36a72e58))

## [2.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.7.0) - 2026-11-29

### Features

- **docx:** Draw a text font's glyph 0 box when its file is not supplied ([b0891f5](https://github.com/ChristopherVR/ooxml/commit/b0891f5d3b638e511e14212b8f1956b30fee106e))

### Bug Fixes

- **docx:** Give each missing-glyph box its own CID and Unicode value ([9b375b4](https://github.com/ChristopherVR/ooxml/commit/9b375b450673e31394835f4d3de9221e4a3b991a))
- **docx:** Draw the w:hAnsi range with the run's hAnsi font ([4f1be90](https://github.com/ChristopherVR/ooxml/commit/4f1be90e323b2b306fe3600af6c0cd7ff53df1f3))
- **docx:** Never draw a Unicode picture equivalent in a symbol font ([91fd46d](https://github.com/ChristopherVR/ooxml/commit/91fd46d1eed48a202b255b992d4a5287bfe3b446))
- **pptx:** Print symbol-font text with the screen's unicode fallback ([a6000f0](https://github.com/ChristopherVR/ooxml/commit/a6000f0bdc8ce7ec68b53390a95e59ecdd2c00fc))
- **docx:** Place print layout dot leaders on word's page grid ([ccb9335](https://github.com/ChristopherVR/ooxml/commit/ccb93357c4b43855429992741ba5024f997ed2f1))
- **docx:** Draw and measure small caps as word does ([4929238](https://github.com/ChristopherVR/ooxml/commit/4929238645bc8602526722d394dccf3ab8f19670))
- **pptx:** Draw a:sym text in its symbol face in the svg export ([399261a](https://github.com/ChristopherVR/ooxml/commit/399261a69c145433e015644e98fdaec2d42a02c7))
- **pptx:** Draw svg export bullets at their own size and colour ([064341d](https://github.com/ChristopherVR/ooxml/commit/064341d627115cdafd6758c4d6f819bac83a94a2))
- **visio:** Measure shaped text and right-to-left paragraphs like visio ([a552139](https://github.com/ChristopherVR/ooxml/commit/a55213950e89b6f07f7cf7e08f4703f577ec6a50))
- **docx:** Write pdf baselines where word's pdf writer puts each row ([fe1adcf](https://github.com/ChristopherVR/ooxml/commit/fe1adcffa4fc9ad47caff14db8e39a8847458e51))
- **docx:** Keep the hAnsi font a run inherits when it names an ascii font ([f4b38ca](https://github.com/ChristopherVR/ooxml/commit/f4b38cae1d224527c7657d872399e9e09e51cb46))
- **docx:** Move centre and decimal tab text left when it would pass the margin ([98658e8](https://github.com/ChristopherVR/ooxml/commit/98658e82b2431e0eb86b405e43970d70a47c7850))
- **docx:** Grid the tab leaders of turned text boxes on the page ([892a674](https://github.com/ChristopherVR/ooxml/commit/892a674025731cd07df0cc4177e7f788642672fc))
- **pptx:** Draw small caps as powerpoint does ([6fb8268](https://github.com/ChristopherVR/ooxml/commit/6fb8268f7daba6a701f3e80ac96e193d2800fe72))
- **pptx:** Draw small caps in cells, tabs, ruby and editors ([9e49010](https://github.com/ChristopherVR/ooxml/commit/9e4901056ab39d3d9d880744f4d1b00a69e4a018))
- **pptx:** Strike and kern small caps as powerpoint does ([5879ef9](https://github.com/ChristopherVR/ooxml/commit/5879ef9c7bbc35029fb2afee01e4ca9b3f42eeb4))
- **docx:** Turn the text of a rotated text box in the pdf export ([99c97d6](https://github.com/ChristopherVR/ooxml/commit/99c97d63fcbc6987de085d2c5cc412f2f42bc10f))
- **docx:** Draw a question mark in the glyph 0 box of calibri, cambria and aptos ([edcf0f6](https://github.com/ChristopherVR/ooxml/commit/edcf0f6ac86e2110fe924c3a05a9bcbef29e94da))
- **visio:** Draw small caps as visio does, from the style bit ([aa6d46c](https://github.com/ChristopherVR/ooxml/commit/aa6d46c750a52bdec62199a9c3f50d921c85f3d2))
- **docx:** Write pdf positions in word's 1/3000 inch units ([3557463](https://github.com/ChristopherVR/ooxml/commit/3557463fc652b438845a2b9d7672703b95bffc0d))
- **docx:** Compress overfull tag lines by word's whole-row rule ([7dd46ba](https://github.com/ChristopherVR/ooxml/commit/7dd46ba93619efb7182133d942edf37b0e55aae5))
- **docx:** Fill the line from a tab whose text cannot fit moved ([718a8ed](https://github.com/ChristopherVR/ooxml/commit/718a8ed6fef8ed32e44cbb9a90b4fec99a98ada1))
- **pptx:** Break the svg exporter's import cycle through bullet-list ([296ba82](https://github.com/ChristopherVR/ooxml/commit/296ba82a5e7293d0877318811af636e587cd31e6))
- **docx:** Match word's pdf baseline, per-glyph advance, and tag compression rules ([dd7aa60](https://github.com/ChristopherVR/ooxml/commit/dd7aa60a3b91658eaf55948cd04c5fbee0c989cc))
- **docx:** Preserve literal hyphens and mixed-run kerning ([c5e9d63](https://github.com/ChristopherVR/ooxml/commit/c5e9d63f54c4dcc7395857a27d4bc0a2089071eb))
- **docx:** Resolve Word merge and PDF export regressions ([16adbee](https://github.com/ChristopherVR/ooxml/commit/16adbeef6d0ccb08e88802958e8614c7944d5203))
- **docx:** Count formatted control ends and use precise PDF character spacing ([726b2ec](https://github.com/ChristopherVR/ooxml/commit/726b2ec849862e56eed66e6f777fa0ecbf6db818))
- **docx:** Correct print layout fonts and tracked changes ([c435d25](https://github.com/ChristopherVR/ooxml/commit/c435d254cd858ed2a58fc234889405e6c6918b36))
- **docx:** Preserve content outside repeating merge fields ([2f91349](https://github.com/ChristopherVR/ooxml/commit/2f91349dbc6d3eee7bf3a10a841162fde2329774))

### Performance

- **docx:** Keep the pdf export's default glyph lookup in the lazy chunk ([2475004](https://github.com/ChristopherVR/ooxml/commit/2475004c81f8a3b6450ecc5caf246392c5c9a643))
- **docx:** Read the line-start page width from the pdf page ([3e2e07c](https://github.com/ChristopherVR/ooxml/commit/3e2e07c58c44a1612a6df205ad5e39078302e40f))

### Refactor

- **drawingml:** Derive the preset colour aliases from the long names ([6e8b24e](https://github.com/ChristopherVR/ooxml/commit/6e8b24ee74039820a57aaa697e3ba73dad2d069f))
- **pptx:** Move the built-in table styles into the core ([79b60fb](https://github.com/ChristopherVR/ooxml/commit/79b60fb4f8fa59456c3c8f12f81ac93c43d4ddb4))
- **geometry:** Share the preset shape guide helper ([e9728ed](https://github.com/ChristopherVR/ooxml/commit/e9728ed2d395c3e50ce26327fe25697c43d65a62))

### Testing

- **docx:** Drop an unused import from the small caps tests ([536c915](https://github.com/ChristopherVR/ooxml/commit/536c91538249f98083a8ac1f022424642cfc61c5))
- **pptx:** Pin the a:buSzPts bullet size to powerpoint 16 ([2d9db27](https://github.com/ChristopherVR/ooxml/commit/2d9db2750b456e57cf9d07d2ae1fa3f344d0a04c))
- **docx:** Pin small caps with horizontal scaling against Word ([f1328f8](https://github.com/ChristopherVR/ooxml/commit/f1328f85b3a67040a0c6159004751386488bb126))
- **docx:** Verify exact drawing geometry across Word views ([3bf01a9](https://github.com/ChristopherVR/ooxml/commit/3bf01a9ac4b79dd0aa4cbe68fe41522c1df9ee09))

## [2.6.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.6.3) - 2026-11-29

### Bug Fixes

- **docx:** Measure text at a reference size and scale it ([c2b262f](https://github.com/ChristopherVR/ooxml/commit/c2b262f6bcf8fe3eb6652436ac365c871599b75d))
- **docx:** Measure and draw runs without ligatures by default ([61d7fbd](https://github.com/ChristopherVR/ooxml/commit/61d7fbd65c3a3336676d92a763316bb6f61c315f))
- **docx:** Anchor a text box's pdf leader dots on the page grid ([c05c412](https://github.com/ChristopherVR/ooxml/commit/c05c412c5a10794f5877b736c60ba28d4cea0f28))
- **docx:** Space pdf leader dots by word's rounded advance at drawn size ([6cf889f](https://github.com/ChristopherVR/ooxml/commit/6cf889f16c00da4c7a179a3bb0301864acd1442e))
- **docx:** Justify only the spaces after a line's last tab ([5ee3d77](https://github.com/ChristopherVR/ooxml/commit/5ee3d7755c8b170630bf7f26db6e05a0789e3973))
- **docx:** Draw symbol-font gaps and glyph 0 as word does in the pdf ([bb96270](https://github.com/ChristopherVR/ooxml/commit/bb96270958566a9a3cf34267f1f52aa6343e698c))

### Performance

- **docx:** Load the pdf export's text helpers as one chunk ([5d9825d](https://github.com/ChristopherVR/ooxml/commit/5d9825d1e6a9d9eb5edff983f8fa00a9888e94d2))

## [2.6.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.6.2) - 2026-11-28

### Bug Fixes

- **docx:** Place the line gap above the text in the viewer as word does ([2d6cc15](https://github.com/ChristopherVR/ooxml/commit/2d6cc153a82ddb68787ca2acb8607195e7129695))
- **docx:** Take the larger descent of a list label and its text ([cc24cb7](https://github.com/ChristopherVR/ooxml/commit/cc24cb7d0180917a028e1f16056021222e69671b))
- **docx:** Ignore a space-only run when sizing a line ([6b3836c](https://github.com/ChristopherVR/ooxml/commit/6b3836c3ab45df605ddffa45f01cc2d424760678))
- **docx:** Keep script height and add w14:shadow room in line height ([a482a0d](https://github.com/ChristopherVR/ooxml/commit/a482a0d93907315ff9fda4785b1fc121af02a918))
- **docx:** Keep words together across a space next to a nbsp ([ab84ac9](https://github.com/ChristopherVR/ooxml/commit/ab84ac9e7a358b7bd1b08c1459955576b0034c59))
- **docx:** Keep a word with the content control start tag after it ([6956071](https://github.com/ChristopherVR/ooxml/commit/6956071bee6aefb57493e5e0ef7d0cff20ea15d2))
- **docx:** Measure and draw small caps spaces at the reduced size ([d9cba6c](https://github.com/ChristopherVR/ooxml/commit/d9cba6cc509b3668b551f18c021757bd70ddb9e9))
- **docx:** Move a text box word that overflows a justified line ([3713afc](https://github.com/ChristopherVR/ooxml/commit/3713afc33958ed91eab9fbcfc58aa27456af36a7))
- **docx:** Align tables wider than the text area ([600857a](https://github.com/ChristopherVR/ooxml/commit/600857acf2874c4eec9325af2e068c9fd77903b9))
- **docx:** Add the horizontal border to a minimum row height ([5ee83e0](https://github.com/ChristopherVR/ooxml/commit/5ee83e00c0a9ac207e26029eb3affd70b2493439))
- **docx:** Reserve horizontal borders in tables without vertical ones ([96fc07d](https://github.com/ChristopherVR/ooxml/commit/96fc07d15d0031f816f36f56035bc43556bd6694))
- **docx:** Keep the space before of a row moved to a new page ([2f5a114](https://github.com/ChristopherVR/ooxml/commit/2f5a114d7a17145f3a9ecdf802ee0419c8141228))
- **docx:** Keep the first merged row at its height when the last row breaks ([981955d](https://github.com/ChristopherVR/ooxml/commit/981955dbb66a65f710e07deb209fcb88a14a72d5))
- **docx:** Centre a vertical merge that starts at the top of a page ([806f73d](https://github.com/ChristopherVR/ooxml/commit/806f73d5c93df1acd3d1089bcfc293169cd476a3))
- **docx:** Shade the whole merged cell from its restart cell ([6cbb1d8](https://github.com/ChristopherVR/ooxml/commit/6cbb1d863f0aa51bd06c900a77ef6175a98d6da5))
- **docx:** Join paragraphs whose mark is inserted then deleted ([fa980ee](https://github.com/ChristopherVR/ooxml/commit/fa980ee93873c1e0a1bbd223189cccc2171fc828))
- **docx:** Wash out any vml picture in the pdf export ([d0000cf](https://github.com/ChristopherVR/ooxml/commit/d0000cfe0d7e11b549634472d7ce781420df4d94))
- **docx:** Kern pdf text pair by pair, including pairs with the space ([7411daf](https://github.com/ChristopherVR/ooxml/commit/7411daf4ed3e7917c57d49e6024d8bdd315845d0))
- **docx:** Keep the insertion of a deleted paragraph mark ([3ad0ee0](https://github.com/ChristopherVR/ooxml/commit/3ad0ee0b8417f7805dfcc2ee0d9d415768a2d39e))
- **docx:** Count space after the last header or footer paragraph ([d5cd5bb](https://github.com/ChristopherVR/ooxml/commit/d5cd5bbf3eedf7680772d2b2f9a065e3b8ef6b85))
- **docx:** Evaluate PAGE fields inside header and footer text boxes ([b6b5743](https://github.com/ChristopherVR/ooxml/commit/b6b574316bb3ffbb441f1774fcb8447f1113250b))
- **docx:** Honour wrap distances, effect extent and pct offsets ([03f2685](https://github.com/ChristopherVR/ooxml/commit/03f2685fec7dd172a133dd177b71e857c7d7b15a))
- **docx:** Split page breaks that share a run with text ([781f456](https://github.com/ChristopherVR/ooxml/commit/781f456096ec6932a6e34db26a1c9b3fb36d670a))
- **docx:** Count the space after of a keep-with-next paragraph ([c59e8fc](https://github.com/ChristopherVR/ooxml/commit/c59e8fc10d6501d34e589e0cb6fe67cf5e0c17e9))
- **docx:** Fit paragraph borders above the bottom margin ([beaf02c](https://github.com/ChristopherVR/ooxml/commit/beaf02c41da4639bfd90e461238edfa299af86fa))
- **docx:** Size compound paragraph borders as word does ([ac3ce3e](https://github.com/ChristopherVR/ooxml/commit/ac3ce3e44206253af31679dbd4010a2aa1de7261))
- **docx:** Apply themeShade and themeTint to borders ([f9e9080](https://github.com/ChristopherVR/ooxml/commit/f9e90800d04a2baa0d8717a6193717fd79c2603f))
- **docx:** Place pdf baselines on word's line rows ([5fa354c](https://github.com/ChristopherVR/ooxml/commit/5fa354c607bae070ea8131f596558db781ef524e))
- **docx:** Apply tab stops defined in paragraph styles ([eb72f98](https://github.com/ChristopherVR/ooxml/commit/eb72f98015d542fa2e22e97f3d6ee7e69b021685))
- **docx:** End text after a right tab at the margin ([c6495c6](https://github.com/ChristopherVR/ooxml/commit/c6495c6409b90157f404f29c327b488f2cc0e057))
- **docx:** Draw pdf dot tab leaders at the font advance ([9c93ef1](https://github.com/ChristopherVR/ooxml/commit/9c93ef1fc66e9a5978413e1667850e23b29cc14e))
- **docx:** Fit text after a right tab from its stop, not a sum ([e928551](https://github.com/ChristopherVR/ooxml/commit/e928551f732a022e4c68ad2cb86106b2dee5bdd2))
- **docx:** Format list numbers with the paragraph mark ([33ba5ab](https://github.com/ChristopherVR/ooxml/commit/33ba5abbd4c5143365a0eceeb1bd28cd54c23f47))
- **docx:** Stop the tab after a list number at the hanging indent ([fcf7e97](https://github.com/ChristopherVR/ooxml/commit/fcf7e97e82b4869c43e268a89d3f58aa696d440d))
- **docx:** Move a left tab to the next line when its text does not fit ([dbce6ab](https://github.com/ChristopherVR/ooxml/commit/dbce6ab30657aaccae6a8b16b209f2286e1f9035))
- **docx:** Move a table row whose minimum height does not fit ([ff1ed92](https://github.com/ChristopherVR/ooxml/commit/ff1ed92b14474504a26ff3da9d88a391ff0be8fc))
- **docx:** Keep the reference line of a footnote that does not fit ([59f39d2](https://github.com/ChristopherVR/ooxml/commit/59f39d267e159a13d8a1a723f49fd082c5d13cbd))
- **docx:** Put the exact line baseline at 80% of the line height ([c77f33d](https://github.com/ChristopherVR/ooxml/commit/c77f33d0a0d251c5321d986016f36b5b70aa722e))
- **docx:** Group paragraphs that share only a between border ([5a5f45d](https://github.com/ChristopherVR/ooxml/commit/5a5f45dcbcdf7d66bdf9b499e5f8df3f80a8f49c))
- **docx:** Leave tags after untagged controls out of line breaking ([5f2c41f](https://github.com/ChristopherVR/ooxml/commit/5f2c41f57e39d7acee77b172eb5325c1ed50600a))
- **docx:** Keep uncounted tags out of the line height ([cf8dc7d](https://github.com/ChristopherVR/ooxml/commit/cf8dc7d4476f8f7a92d14f102311803edb98c49b))
- **docx:** Draw compound paragraph borders with word's bands ([77ba712](https://github.com/ChristopherVR/ooxml/commit/77ba7124c933d391bf2e506f7ec9a71a9030062d))
- **docx:** Use fonts embedded in the document for pdf export ([2c6bf65](https://github.com/ChristopherVR/ooxml/commit/2c6bf6523ece7e73cdce16a1800e6a09abfdf1be))
- **docx:** Embolden bold pdf text in a family without a bold face ([cfb1f01](https://github.com/ChristopherVR/ooxml/commit/cfb1f01acca65a17a0ede43b9c90a9610ad2a5a1))
- **docx:** Draw the missing-glyph box for a symbol code without a glyph ([8e1d0c3](https://github.com/ChristopherVR/ooxml/commit/8e1d0c3c4d79ce359bfe105eaaae29fcea95d9c9))
- **docx:** Fit the synthetic bold pen to word's measured width ([0e1d35a](https://github.com/ChristopherVR/ooxml/commit/0e1d35a604e611f96d2d891030c44fb2938c858e))
- **docx:** Match word's missing-glyph box for symbol fonts ([5abdd14](https://github.com/ChristopherVR/ooxml/commit/5abdd14dd4d4188fccaa2ec9f168c4c83c463951))
- **docx:** Load fonts embedded in the document in the editor ([f5aebd7](https://github.com/ChristopherVR/ooxml/commit/f5aebd76d22b1ab90bf512dd89791758b7ec380a))
- **docx:** Squeeze a justified line for the part after a hyphen ([ba4c39e](https://github.com/ChristopherVR/ooxml/commit/ba4c39e9cf624d03b0b4e924b1ac5ed3e6b95f6d))
- **docx:** Take tag lift off the paragraph's last line ([5ef327c](https://github.com/ChristopherVR/ooxml/commit/5ef327cc6fdfa85fe910b2f4df68b1ffd013838b))
- **docx:** Give a paragraph ending in a line break an empty last line ([c36e40f](https://github.com/ChristopherVR/ooxml/commit/c36e40f8ac5d27a8caabb5cbb588bcf059cad061))
- **docx:** Keep space before after a page break that opens a paragraph ([2ef9c37](https://github.com/ChristopherVR/ooxml/commit/2ef9c37ab1ebd97aa2fbae183edf0db5998436dd))
- **docx:** Draw a bullet whose level text is a soft hyphen ([5acbdd9](https://github.com/ChristopherVR/ooxml/commit/5acbdd9bf026b23186012d46c154cd5c513622fd))
- **docx:** Draw vml horizontal rules and keep their line height ([8a5e372](https://github.com/ChristopherVR/ooxml/commit/8a5e3726ee4b1e33e695f8161055293a259a4a99))
- **docx:** Put pdf dot leaders on the page grid in the cells that fit ([b9c658d](https://github.com/ChristopherVR/ooxml/commit/b9c658d89829ce6266fd74e7e7bbcb79c0e98d88))
- **docx:** Draw a private-use character as its font's glyph 0 ([829d4fa](https://github.com/ChristopherVR/ooxml/commit/829d4faa29ccaf54fe85727a380c1dd0dad71072))
- **docx:** Start no page for a page break that ends the document ([125f9f6](https://github.com/ChristopherVR/ooxml/commit/125f9f67f727f1c6d11d3031f4c3290b35c6200c))
- **docx:** Draw automatic text white on dark shading ([9f30d5d](https://github.com/ChristopherVR/ooxml/commit/9f30d5db7fcf2acb64b8fcff5460efdc0e3b3ce4))
- **docx:** Give the emoji variation selector no width ([375ce09](https://github.com/ChristopherVR/ooxml/commit/375ce0975a0d071a05016fc0ce06cabf64db7b55))
- **docx:** Draw colour emoji as their COLR layers in the pdf export ([d9690c8](https://github.com/ChristopherVR/ooxml/commit/d9690c82f1fa00f6d8d2c535471bbb372f2e355c))

### Performance

- **docx:** Load the embedded font reader only for documents that embed fonts ([d62da62](https://github.com/ChristopherVR/ooxml/commit/d62da6218bde9f56544a7fc314ba475b0cc81a24))
- **pdf:** Bring the word pdf export and pdf writer under budget ([ae6938a](https://github.com/ChristopherVR/ooxml/commit/ae6938aeba01d207c0227a34a5606b6afb982b26))

### Testing

- **docx:** Pin mixed-font line height against word ([07298e9](https://github.com/ChristopherVR/ooxml/commit/07298e92c0c989eab72e5d3bc2df9ba672ef844a))
- **docx:** Drop unused test helpers that fail lint ([52b3ff1](https://github.com/ChristopherVR/ooxml/commit/52b3ff1e85088de3b40cbcf5c4a3ba0564aa49c8))

## [2.6.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.6.1) - 2026-11-28

### Bug Fixes

- **docx:** Scale the justified word squeeze by the spaces on the line ([c9408a8](https://github.com/ChristopherVR/ooxml/commit/c9408a81e3686c2f8e4753ffbffbc737fcc582a6))
- **docx:** Measure font line heights without whole-pixel rounding ([92348a4](https://github.com/ChristopherVR/ooxml/commit/92348a4dddbb081a3e0f1bda633ec5558a055d94))
- **docx:** Draw pdf text at word's 1/600 inch sizes ([3a65d1a](https://github.com/ChristopherVR/ooxml/commit/3a65d1ae95a5ec24069fbccfec292f129814ea36))
- **docx:** Place pdf baselines and leading as word does ([615d3ba](https://github.com/ChristopherVR/ooxml/commit/615d3bae143c7150adadc24f573be9008135ea41))

## [2.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.6.0) - 2026-11-28

### Features

- **docx:** Export headless merge field filling from the docx entry ([ed49c54](https://github.com/ChristopherVR/ooxml/commit/ed49c541168e6e03e8b2cd6cbd3d7a13af5006ee))
- **docx:** Fill content control templates headlessly ([b1fdc6d](https://github.com/ChristopherVR/ooxml/commit/b1fdc6d77953f85b39caf5c3a1e631e8a5ee800a))

### Bug Fixes

- **drawingml:** Escape inkml svg attributes ([6e19859](https://github.com/ChristopherVR/ooxml/commit/6e1985955b4936e9652e2d7a67a4232092576abc))
- **xlsx:** Keep shape svg ids to name characters ([664c2dd](https://github.com/ChristopherVR/ooxml/commit/664c2dda60c5f9b3504f25926cb4e8801b3b104f))
- **docx:** Parse table cell numbers without ambiguous spaces ([5431891](https://github.com/ChristopherVR/ooxml/commit/5431891c41061c255405e7ec018d1a1ff27ef0dc))
- **docx:** Trim html merge trailing spaces with a scan ([afa7993](https://github.com/ChristopherVR/ooxml/commit/afa7993dd7427ec04de12135f4fa0649db7f86dd))
- **pdf:** Read svg transform lists with a linear scanner ([94b78c2](https://github.com/ChristopherVR/ooxml/commit/94b78c26a97fd5680dd1e8dca3ae04b8774fea1b))
- **visio:** Match page name fields without ambiguous spaces ([472d6f4](https://github.com/ChristopherVR/ooxml/commit/472d6f47bad78024c6e0a3b0be965d17e7bb0e0d))
- **math:** Escape backslashes in linear normal text ([2814400](https://github.com/ChristopherVR/ooxml/commit/2814400a85edec7e44e218b32b7a5fd891e6e71b))
- **docx:** Decide bibliography parts by the parsed root namespace ([433feae](https://github.com/ChristopherVR/ooxml/commit/433feaecb0b499990860e48c5eb20e8fb88e9037))
- **visio:** Prove master independence without rebuilding each master ([021faef](https://github.com/ChristopherVR/ooxml/commit/021faef34d6c7c1ba8c2bda88d687b97c11a7383))
- **docx:** Share merge and save state between entry bundles ([357e8a6](https://github.com/ChristopherVR/ooxml/commit/357e8a6494a8d63ec8f7d6de3c429e67f99e81c0))
- **docx:** Give each unsupported merge field its own reason ([1aced85](https://github.com/ChristopherVR/ooxml/commit/1aced8546c9effc06947151c50f0853e432acbeb))
- **docx:** Squeeze justified lines for a word split across runs ([f586c65](https://github.com/ChristopherVR/ooxml/commit/f586c65602ad53a78a38b71da969db3fde869525))
- **docx:** Draw symbol characters and symbol fonts in the pdf export ([ad17f8e](https://github.com/ChristopherVR/ooxml/commit/ad17f8edf96b102fe16b4bdaf79222c7174c795a))
- **docx:** Map symbol font list bullets to their glyphs ([18fb1d9](https://github.com/ChristopherVR/ooxml/commit/18fb1d93e7ba6ecb5a1df2656ebe2b6e90d7cf04))
- **docx:** Drop accents from french caps as word prints them ([59243c4](https://github.com/ChristopherVR/ooxml/commit/59243c49b281e5996f80ca50a0435e6ec2640c45))
- **docx:** Show merge field names in headers outside a mail merge ([db1df75](https://github.com/ChristopherVR/ooxml/commit/db1df759a9439e184d6b98c673156d3b84690eb9))
- **docx:** Keep paragraphs with text-font symbols editable ([d5dce39](https://github.com/ChristopherVR/ooxml/commit/d5dce3996bc34a1734f3b77f80fe8b56da355f2c))
- **docx:** Fill header and footer merge fields as text ([d888d2c](https://github.com/ChristopherVR/ooxml/commit/d888d2c13a0cc5e400318b8712382834474aa6ec))
- **docx:** Keep outer content controls the model does not track ([b21c428](https://github.com/ChristopherVR/ooxml/commit/b21c4286a8cab13b44d38abef9d336875f3fde18))
- **docx:** Let a short last word take the full squeeze Word allows ([c935363](https://github.com/ChristopherVR/ooxml/commit/c93536391ae1b7cc52979779b0e93606d25cc998))
- **docx:** Slant italic text in a PDF when the family has no italic face ([c8ce91a](https://github.com/ChristopherVR/ooxml/commit/c8ce91af7fbb8b6cbac622ac674ff9bdc3bb97cf))
- **docx:** Paint table cell shading before cell text in the PDF export ([ad7e622](https://github.com/ChristopherVR/ooxml/commit/ad7e6222f958837b719cdfd943cc68bc318c4872))
- **docx:** Shear text shadow outlines and detect italic fonts in PDF export ([8ba9d52](https://github.com/ChristopherVR/ooxml/commit/8ba9d525fbb5805ed1d938f99160a7fd4c1f2ee5))
- **docx:** Join deleted paragraph marks in PDF export without markup ([1586a1e](https://github.com/ChristopherVR/ooxml/commit/1586a1e4c64bce17b69145c05577dd88198597b1))
- **docx:** Drop deleted table rows in PDF export without markup ([8e3486a](https://github.com/ChristopherVR/ooxml/commit/8e3486a805fb805105860ed25b5364e935a2870f))
- **docx:** Keep sections, vertical merges and nested cells in the final view ([1e07255](https://github.com/ChristopherVR/ooxml/commit/1e07255f199e559bc0fcaac649c264cf2e12622a))
- **docx:** Draw a tag for every nesting level of tagged content controls ([0652144](https://github.com/ChristopherVR/ooxml/commit/06521445b8f507d7e1fa6bf19020cd2399534c32))
- **docx:** Draw paragraph border shadows and reserve their room ([406b0c1](https://github.com/ChristopherVR/ooxml/commit/406b0c1ca5283f8293f252d79f17c7848fc9a6bb))
- **docx:** Keep the outer content controls of a run through editor edits ([666c0dc](https://github.com/ChristopherVR/ooxml/commit/666c0dcc36a8cff35384e401cc9a6712707ae1b0))
- **docx:** Start the right border shadow at the top only for a group's first paragraph ([c6674df](https://github.com/ChristopherVR/ooxml/commit/c6674df7b0c99b1c886d66743209cbc5399c9011))
- **docx:** Keep white white in washed-out picture watermarks in the PDF ([94675a7](https://github.com/ChristopherVR/ooxml/commit/94675a72d7f265ac5f77d67a542b2a84693a3a61))
- **docx:** Stroke zero-extent lines and connectors in the PDF export ([9b2dcce](https://github.com/ChristopherVR/ooxml/commit/9b2dcce6829ec1088ae8ef844f430fbb33ae43ab))
- **docx:** Keep shadow and glow on level lines in the shape svg ([8fbc043](https://github.com/ChristopherVR/ooxml/commit/8fbc043519f8e4981dfc3d7ebf74c418c3a8fc21))
- **docx:** Share Word's washout map across the PDF, canvas and Print Layout ([b0698b9](https://github.com/ChristopherVR/ooxml/commit/b0698b9ee8b277553af2abdc25db4ebba9dfd119))
- **docx:** Measure paragraph indents from the margin beside a float ([06cc875](https://github.com/ChristopherVR/ooxml/commit/06cc875c7f7c323e3468d08429d9159dd970bfa2))
- **docx:** Start text after a legacy list marker at the legacy indent ([65cbc34](https://github.com/ChristopherVR/ooxml/commit/65cbc34e690d1e57f0c18e0ced7d9b3dc74b3cf6))
- **docx:** Keep negative indents and share the legacy marker rule ([21ddfe4](https://github.com/ChristopherVR/ooxml/commit/21ddfe4cde9470ce7ba6cce0a8a49acd67c588a1))

### Performance

- **docx:** Load the symbol font tables only for pdf export ([5e51504](https://github.com/ChristopherVR/ooxml/commit/5e51504f6ea424bd8030f090dc36f68f1ea915b8))
- **docx:** Measure split words once when squeezing justified lines ([a7f809c](https://github.com/ChristopherVR/ooxml/commit/a7f809c080a049a8f6d556c874a8b1d5571b8d4e))
- **docx:** Trim the symbol and caps helpers in the layout bundle ([d3c1290](https://github.com/ChristopherVR/ooxml/commit/d3c129025fc83e0687198fafeba3bb5582f8ad39))
- **docx:** Share the chart renderer between docx/layout and chart ([2a2979f](https://github.com/ChristopherVR/ooxml/commit/2a2979fb833698adb19fb7ab12ba9ee20bbd11a3))
- **docx:** Load the pdf watermark painter only for pages with a watermark ([569e093](https://github.com/ChristopherVR/ooxml/commit/569e093e19051f304d016cdcb56b71a72faf5f22))

### Testing

- **xlsx:** Give the shape id prefix cases a complete text body ([c49d3ae](https://github.com/ChristopherVR/ooxml/commit/c49d3ae7d3dcd32c60d7e4088e2f1c22faef63c3))
- **docx:** Open saved content control templates with the guarded zip reader ([789a77d](https://github.com/ChristopherVR/ooxml/commit/789a77d881af78a2e9fdc65683783d2bcbe2b4f5))
- **docx:** Assert painted lines for the final-view PDF export ([e3a2ecb](https://github.com/ChristopherVR/ooxml/commit/e3a2ecba7366f51cb4ff3d0c8aa8c4566673f85d))

### Styling

- **docx:** Format the legacy numbering and float indent changes ([062dff8](https://github.com/ChristopherVR/ooxml/commit/062dff8428f57af2ce392a638ef0556aa44e87df))

## [2.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.5.0) - 2026-11-27

<!-- release-notes: 2.5 -->

This release fills in the Office models behind the new Word, Excel, PowerPoint and Visio ribbons. Word gains a headless mail merge (`ooxml-core/docx/mail-merge`, which also fills one template from values with `listMergeFields` and `mergeFields`), Save as PDF in Node without the editor (`ooxml-core/docx/pdf-export`, on the vector writer `ooxml-core/pdf/write` that PowerPoint and Visio share), document design, styles, reference fields, equations, ink and package signing. Excel gains PivotCharts, recommended PivotTables, rich values, in-cell pictures and ink; PowerPoint native animation timing, picture edits and progressive slide previews; Visio stencil authoring, new picture formats and embedded objects; and `ooxml-core/automation/add-ins` validates local Office add-in manifests. Saves can be made reproducible byte for byte, new files name their fonts through the theme, and the writer bugs that generating the twelve sample files found are fixed. Version 2.2.0 was prepared on 2026-11-26 but never published; its changes are part of this release. Upgrade together with the packages under "Released together"; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md) gives the before and after for the one breaking change and each behaviour change.

**[Introducing OOXML 2.5](https://christophervr.github.io/ooxml/releases/2.5/)** tells the story of this release. Every change to ooxml-core is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.5/#changes-core) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5.md#changes-core)).

### Breaking changes

- **`ooxml-core/xlsx/ui` string tables:** `COMMAND_TABLES`, `commandStrings` and the ten `*_STRINGS` command tables are no longer exported. The French, German, Spanish and Simplified Chinese dictionaries load on demand: await `loadEditorStrings(locale)`, then use `translate` or `STRINGS`, which read English until the language has loaded ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#excel-command-string-tables-moved-behind-loadeditorstrings)).

### Behaviour changes

- **New files:** a new Word document saves a whole settings part with compatibility mode 15, the default theme and styles that refer to the theme fonts instead of naming Calibri; new workbooks, Visio drawings and chart workbooks take their fonts from `OFFICE_THEME_FONTS`, and every ZIP entry is dated 1980-01-01 ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#new-files-name-their-fonts-through-the-theme)).
- **Ink:** saved ink states its brush width and height in centimetres; ink saved by 2.1 still reads back at its old width ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#ink-brush-widths-are-written-in-centimetres)).
- **Visio recordsets:** an imported data recordset is numbered from 1 and writes its `_Visio_RowID_` column first, as Visio does ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#visio-recordsets-are-numbered-from-1)).
- **Collaboration:** Excel's mapping shares PivotTables, in-cell pictures and ink, and Word shares Outline edits; a 2.1 client in the same room does not see them, so upgrade every client of a room together ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#more-is-shared-in-collaboration)).
- **On-demand code:** Excel's non-English dictionaries, the mail merge fill functions, the InkML reader and writer and PowerPoint's legacy `.ppt` code and slide previews load on first use, so deploy every file of `dist` ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#more-code-loads-on-first-use)).
- **Dependencies:** `xml-crypto` is no longer an optional peer; signature verification canonicalises XML itself.

### Added

- **Subpaths:** `ooxml-core/docx/mail-merge`, `ooxml-core/docx/pdf-export`, `ooxml-core/pdf/write` and `ooxml-core/automation/add-ins`.
- **Word:** mail merge with CSV, TSV, `.xlsx` and host recipients read in slices (up to 100,000 records), Word's merge fields, envelopes, labels and email; Save as PDF in Node with text measured from the font files (`createFontFileMeasurer`), kerning and Windows line heights; style creation and editing, document design and `.thmx` themes, index, citation, bibliography and table of authorities fields, drawing arrangement, Word ink, Document Property controls, building blocks shared between documents, signature lines, web video, tracked Outline moves, Draw Table and Eraser grid edits, and legacy VML ink drawn read only.
- **Signing and saving:** `signature.signPackage` writes an Office XML signature (XAdES-BES) through a host `PackageSigner`, and `signature.webCryptoPackageSigner` wraps a Web Crypto key; `ReproducibleSaveOptions` and `seededIdSource` make saves reproducible.
- **Excel:** PivotCharts, recommended PivotTables, PivotTable styles and layouts, rich values, in-cell pictures, linked data cards, `IMAGE()` through `createFetchImageProvider`, shapes, text boxes, notes, headers and footers, page setup, drawing arrangement, chart shape and WordArt formats, and Excel ink.
- **PowerPoint:** native animation timing edits and the Animation Painter's template, picture edits, pictures into a picture SmartArt layout, SmartArt formatting reset, progressive slide previews and a formattable second value axis on a new chart.
- **Visio:** stencil authoring and `.vssx` saving, Edit Master formatting, Visio's handles on built-in masters, SVG, BMP, TIFF and EMF pictures, embedded OLE objects drawn from their previews, connector copies, drops, reroutes and parallel spacing.
- **Shared:** one InkML model, reader and writer for Word, Excel and PowerPoint, the picture and shape style catalogues and theme gallery, linear equation build-up and galleries in `ooxml-core/math`, and TrueType kerning and vertical metrics in `ooxml-core/text`.

### Fixed

- **Word layout:** line wrapping matches Word 16 on the reported documents, contextual spacing drops only the flagged paragraph's space (#359) and multiple line spacing puts its extra space below the text (#360), and floats, table style formatting and paragraph borders follow Word's rules.
- **Writers:** a new Word document's numbering part, text boxes, repeating section controls and section break borders; a combination chart's groups, legend-free and lineless charts and the embedded workbook after a row or series is removed; note boxes and slicer fallback ids in Excel; SmartArt arrows; and Visio master names, theme extensions and text field formats.

### Released together

- [`ooxml-ui` 2.5.0](https://github.com/ChristopherVR/ooxml/blob/main/src/ui/CHANGELOG.md): the ribbons, dialogs, panes and Draw tabs built on these models.
- [`ooxml-mcp` 2.0.1](https://github.com/ChristopherVR/ooxml/blob/main/mcp/CHANGELOG.md): the combined MCP server, with its rewritten README.
- [Word packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/CHANGELOG.md): the six `docx-*-viewer` bindings 2.1.0, `docx-core` 2.0.1 (a re-export of `ooxml-core/docx`) and `docx-viewer-mcp` 2.0.1.
- [Excel packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/CHANGELOG.md): the six Excel bindings 2.1.0, `@christophervr/xlsx-core` 2.0.1 (a re-export of `ooxml-core/xlsx`) and `xlsx-viewer-mcp` 2.0.1.
- [PowerPoint packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/CHANGELOG.md): the React, Vue, Angular and Svelte viewers 5.2.0, `pptx-vanilla-viewer` 4.2.0, `pptx-viewer-core` 5.0.1, `pptx-viewer-mcp` 3.0.1 and `@christophervr/pptx-viewer` 3.0.1, all built on `ooxml-core/pptx`.
- [Visio packages 2.0.1](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/CHANGELOG.md): `visio-core`, the six `visio-*-viewer` bindings and `visio-viewer-mcp`, built on `ooxml-core/visio`.
- [OpenTeams packages 2.0.1](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/CHANGELOG.md): the six `openteams-*-viewer` bindings and `openteams-server`.

## [2.1.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.1.2) - 2026-11-25

## [2.1.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.1.1) - 2026-11-25

### Bug Fixes

- **docx:** Match Word paragraph and page story layout ([8873a17](https://github.com/ChristopherVR/ooxml/commit/8873a17629ee89d792b7ae074b2394a7fe6bbfd4))
- **docx:** Respect font pitch when choosing a fallback ([741573e](https://github.com/ChristopherVR/ooxml/commit/741573e3054314c8cc3ce3073600d2162695599d))

### Chores

- **ci:** Replace vendored ECMA-376 XSDs with OpenXmlValidator and VSDX validator ([6f1a542](https://github.com/ChristopherVR/ooxml/commit/6f1a542c4705f694408ec5d4acd21a373e509d84))

## [2.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.1.0) - 2026-11-25

### Features

- **ui:** Add Office icon, symbol, WordArt and Zoom commands ([f122688](https://github.com/ChristopherVR/ooxml/commit/f1226885ee2c9ad3b9baee408a3fc91ddf2705a2))
- **office:** Extend icon, symbol, WordArt and Zoom workflows ([6668363](https://github.com/ChristopherVR/ooxml/commit/66683637681d54f4980e76fc37372cd8d4dc7bac))
- **pptx:** Add screen capture, photo albums and slide reuse ([c05b53d](https://github.com/ChristopherVR/ooxml/commit/c05b53d266912988b1494f6ab2916c8fd84b1b5b))
- **pptx:** Refresh saved Zoom previews and edit covers ([719a7bb](https://github.com/ChristopherVR/ooxml/commit/719a7bbd87db66e62c0d16063c79b771fda979ed))
- **office:** Close recording, zoom, and graphics editing gaps ([823fdfb](https://github.com/ChristopherVR/ooxml/commit/823fdfb307cbb06abfddfd63924fdce3bbdcae71))
- **ui:** Share local 3d and object insertion across editors ([73c7c38](https://github.com/ChristopherVR/ooxml/commit/73c7c3829be15a0cbf47070228c143fee94cce11))
- **docx:** Insert local 3d models and office objects ([8f6228d](https://github.com/ChristopherVR/ooxml/commit/8f6228d00d4c58b5e3cf7f68591202693f051224))
- **xlsx:** Insert local 3d models and embedded office files ([f6d4ab3](https://github.com/ChristopherVR/ooxml/commit/f6d4ab3cc51680688a314de7785ac030981b211f))
- **office:** Add cameo, forms, and add-in commands ([8398d42](https://github.com/ChristopherVR/ooxml/commit/8398d423d317397d3fe1f796315d284cd0cfa050))
- **visio:** Honor LockWidth, LockHeight and LockAspect during resize ([87c2869](https://github.com/ChristopherVR/ooxml/commit/87c2869b2dd21346e6233ae0f9c2c20b970e19ab))
- **xlsx:** Implement INFO, ASC, DBCS, JIS, PHONETIC and EUROCONVERT ([e960ce7](https://github.com/ChristopherVR/ooxml/commit/e960ce7cf53bc71fe8a11c853a69d7438270145e))
- **docx:** Evaluate AUTHOR/doc-info, IF and = formula fields ([c18ecff](https://github.com/ChristopherVR/ooxml/commit/c18ecffd19174228efc8e94566f2cf153cd98dc0))
- **xlsx:** Trace OFFSET/INDIRECT, add two-digit-year and list-validation error rules, step chosen branches ([3592ca7](https://github.com/ChristopherVR/ooxml/commit/3592ca7a99f349a49b60f97cb832ef2678cff375))
- **visio:** Support periodic NURBS evaluation ([fb70504](https://github.com/ChristopherVR/ooxml/commit/fb70504c1dcfa2a5e5bc397859df1418c63122ea))
- **xlsx:** Support changing workbook themes, colors, and fonts ([5b22209](https://github.com/ChristopherVR/ooxml/commit/5b2220978086dde3edb3ffa3a6d5c2afc91246de))
- **docx:** Apply automatic hyphenation and soft hyphens in layout ([e108e5f](https://github.com/ChristopherVR/ooxml/commit/e108e5f93f8a7630e26ee987b175ce1c074f4f75))
- **xlsx:** Add Subtotal and Consolidate edit operations ([a345253](https://github.com/ChristopherVR/ooxml/commit/a3452538a744ffec16eb1a07dd48c0e91c92f3b1))
- **docx:** Add pure table-level property editing and source-preserving save ([71463aa](https://github.com/ChristopherVR/ooxml/commit/71463aa10871e2c2e6663bd3b366e48ab9db0be4))
- **chart:** Add 3-D chart detail (walls, bar shapes, pie explosion, surface wireframe/contour, data labels) ([12edcbc](https://github.com/ChristopherVR/ooxml/commit/12edcbcfb29d4930df478c79bd49b410f965e7cd))
- **xlsx:** Add host-supplied integration providers and TRIMRANGE ref return ([ab085a0](https://github.com/ChristopherVR/ooxml/commit/ab085a0423fb584007b6f80df372f53c6cc8f643))
- **xlsx:** Add opt-in fetch-backed default providers for WEBSERVICE and IMAGE ([471e7d9](https://github.com/ChristopherVR/ooxml/commit/471e7d9bc3f798a21139848aa52913fa958e543b))
- **docx:** Lay out non-drop-cap w:framePr text frames ([4feadc4](https://github.com/ChristopherVR/ooxml/commit/4feadc4f1efdf52124bc87bd2c1e048ce6018e18))
- **xlsx:** Add Flash Fill and Advanced Filter edit operations ([28b40ee](https://github.com/ChristopherVR/ooxml/commit/28b40eee0ee717dc408f868b88ee11317a6ca305))
- **visio:** Support ChartEx embedded chart reading, rendering and insertion ([1a721c8](https://github.com/ChristopherVR/ooxml/commit/1a721c86b013a7dfb287a225e4c7cc5dff9accb1))
- **visio:** Add Save as template and non-standard signature stripping ([e492036](https://github.com/ChristopherVR/ooxml/commit/e49203668f57fe52f36d48d4b9db2de32b855f50))
- **xlsx:** Wire Flash Fill, Subtotal, Consolidate and Advanced Filter UI ([da14ffe](https://github.com/ChristopherVR/ooxml/commit/da14ffe7c70179f03c6d05c684865f378590ebf5))
- **docx:** Add formatting search and replace criteria ([df6c57c](https://github.com/ChristopherVR/ooxml/commit/df6c57ca47b97c2b0f601e6d6ca50cec58112128))
- **drawingml:** Decode PNG samples and read JPEG components ([f05a5a1](https://github.com/ChristopherVR/ooxml/commit/f05a5a1f0b0feb0298934e37071b0190a0a6a33b))
- **docx:** Save Word documents as real vector PDFs ([d594dc6](https://github.com/ChristopherVR/ooxml/commit/d594dc6a72e9fe0dabc23299a37a0c37ea7b2ffd))
- **drawingml:** Encode RGB and RGBA samples as PNG ([8630d7c](https://github.com/ChristopherVR/ooxml/commit/8630d7c980c602308b14040cee6fd9bbcf6a29cc))
- **docx:** Open PDFs as editable documents ([5fbf424](https://github.com/ChristopherVR/ooxml/commit/5fbf4245775092dc176babcaad71da3b8db8664e))
- **docx:** Export charts, shapes, text boxes and page marks to PDF ([34804a9](https://github.com/ChristopherVR/ooxml/commit/34804a9110a2df04edc8bfbf8531bbbde457d23d))
- **docx:** Rebuild tables, lists and columns from PDFs ([5ebca7e](https://github.com/ChristopherVR/ooxml/commit/5ebca7e72a2e080c5f6f52fe376750909b86759c))
- **pdf:** Read inline images, fax, outline and structure tree ([0b37ab6](https://github.com/ChristopherVR/ooxml/commit/0b37ab6a75d743853c51a21ef164e4b441957357))
- **docx:** Convert PDF footnotes, internal links and rotated text ([5319b22](https://github.com/ChristopherVR/ooxml/commit/5319b22d084adf16251870f672daeb15ceac0c8d))
- **docx:** Add a light pdf-convert entry for the editor ([84a58d4](https://github.com/ChristopherVR/ooxml/commit/84a58d4fe9ec2c9b304ae094538e2c2df03febe0))
- **docx:** Decode JBIG2 and JPEG 2000 images when opening a PDF ([32c32e6](https://github.com/ChristopherVR/ooxml/commit/32c32e6e32826b4c5ae6bb1d186ce3f739bcab92))
- **docx:** Rebuild drawings, notes and table gaps when opening a PDF ([2da3aac](https://github.com/ChristopherVR/ooxml/commit/2da3aac2b7aceccf374f2d9d111acc4d1ee88e11))
- **docx:** Close the remaining Save as PDF gaps ([73618be](https://github.com/ChristopherVR/ooxml/commit/73618bec44cc143552e02ab72ba701b97d6f58bb))
- **xlsx:** Close AutoFilter remainders (table headers, date tree, CF colors and icons) ([cdd2be9](https://github.com/ChristopherVR/ooxml/commit/cdd2be9cdbf7333eae83161cda67ce1720b52409))
- **docx:** Add AutoCorrect and AutoFormat as you type ([336774b](https://github.com/ChristopherVR/ooxml/commit/336774b084d4b173bfbc54f6be00312e1f5f6f9b))
- **docx:** Close remaining Save as PDF gaps (watermarks, shadows, WordArt, lists, balloons, PDF/A-2a, PDF/UA) ([31ff2d1](https://github.com/ChristopherVR/ooxml/commit/31ff2d1f222e5f8a66a52e89c208d567932a7296))
- **docx:** Close remaining PDF import gaps (gradients, patterns, clips, shape text, wpg groups, section endnotes, split rows, ICC, JBIG2 ext) ([4a31b5c](https://github.com/ChristopherVR/ooxml/commit/4a31b5c5416277b1f309964e88fb435b2810a85c))

### Bug Fixes

- **security:** Address open CodeQL findings ([d3cfa23](https://github.com/ChristopherVR/ooxml/commit/d3cfa23a430dad131e7a62a5b6db929b7082ce49))
- **ci:** Preserve Office ribbon and section contracts ([db09977](https://github.com/ChristopherVR/ooxml/commit/db09977aa79fb5fc306c52907977ea30481e157c))
- **security:** Harden inline SVG previews ([a2041da](https://github.com/ChristopherVR/ooxml/commit/a2041dabc71fa57805d9d8e2d7ea772c648a0d51))
- **pptx:** Satisfy the source style check ([60f0215](https://github.com/ChristopherVR/ooxml/commit/60f02157cd6b0571844c4a1d472af82a16a419ff))
- **office:** Expose the new insert controls to ribbon customization ([a7fbe55](https://github.com/ChristopherVR/ooxml/commit/a7fbe557a096e1478639bbcaa662ef950f977298))
- **office:** Restore parity builds and editor startup ([7c63d22](https://github.com/ChristopherVR/ooxml/commit/7c63d229692d9e4565adaafecd46d298900a9c2d))
- **docx:** Correct print layout wrapping and story margins ([293f959](https://github.com/ChristopherVR/ooxml/commit/293f959a59da1e4560b069136e9142dc464f24a2))
- **docx:** Preserve float clearance on continued pages ([30b161f](https://github.com/ChristopherVR/ooxml/commit/30b161f86c8bd83d24ab600dbde57766d137fe06))
- **i18n,pptx:** Translate Cube category and return mutable array in Angular replaceElement ([e04585b](https://github.com/ChristopherVR/ooxml/commit/e04585bef9fa2960dd9845e4eb25386ed174793b))
- **visio:** Open embedded ChartEx workbook with openZip ([c5649db](https://github.com/ChristopherVR/ooxml/commit/c5649db150b50c4cde5bdeca0d5d51a9f021e48a))
- **docx:** Keep auto-fit tables with unbreakable tokens inside the text column ([ae6c4ed](https://github.com/ChristopherVR/ooxml/commit/ae6c4edb1bf8ec43c3a6231aafcea139fb73ba3d))
- **docx:** Draw header and footer tables with their borders ([48fc436](https://github.com/ChristopherVR/ooxml/commit/48fc43622e5a5b892da98730330183dd8ca11466))
- **docx:** Draw a repeating header row once when it moves to a new page ([192b65b](https://github.com/ChristopherVR/ooxml/commit/192b65bf3e4c2df2779d6d8e016b777d02f7c5f1))
- **docx:** Lay Draft view table columns out from the grid ([5ba38f4](https://github.com/ChristopherVR/ooxml/commit/5ba38f4ba19b869cd4292654d74320ed401ef501))
- **docx:** Avoid polynomial regex in autocorrect trailing token lookup ([dd47747](https://github.com/ChristopherVR/ooxml/commit/dd47747adf779decd3295808a01b382978a46e2a))
- **docx:** Split oversized cantSplit rows by default with configurable Word clipping ([#323](https://github.com/ChristopherVR/ooxml/issues/323)) ([7b7890f](https://github.com/ChristopherVR/ooxml/commit/7b7890f88da1e080a52a70f302bd5def9773c92f))

### Testing

- **xlsx:** Measure large paste work independently of CI load ([c5bfaec](https://github.com/ChristopherVR/ooxml/commit/c5bfaecf4610f586f893edd0e19e4eecd4460211))
- **docx:** Add table report fixtures checked against Word ([0574d61](https://github.com/ChristopherVR/ooxml/commit/0574d6102a85b8dec34baf8b1ab20154770f4848))

### Styling

- Format parity changes with oxfmt ([9167622](https://github.com/ChristopherVR/ooxml/commit/9167622d7986a9dc434adf82ff6e123b580a08ef))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 19 updates ([8b8f178](https://github.com/ChristopherVR/ooxml/commit/8b8f1780e565ac02151ddad4f58e3c74903ab2f8))
- **deps:** Apply compatible updates from PRs #326 and #327 ([6130d6a](https://github.com/ChristopherVR/ooxml/commit/6130d6afc55d3f459423042525d735f5d48a2501))
- **deps:** Bump the production-minor-and-patch group across 1 directory with 3 updates ([#328](https://github.com/ChristopherVR/ooxml/issues/328)) ([38becc0](https://github.com/ChristopherVR/ooxml/commit/38becc0cdb61a88f8282f14617a1778f4ffaef5b))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 5 updates ([1de2f58](https://github.com/ChristopherVR/ooxml/commit/1de2f5802035cecc41059252691efc14fc6d2951))
- **deps-dev:** Reconcile development dependency updates ([1b1f293](https://github.com/ChristopherVR/ooxml/commit/1b1f29363b97bb4ac83728892938829dedd0a0b0))
- **ci:** Integrate Office fixes and dependency updates ([3d436e0](https://github.com/ChristopherVR/ooxml/commit/3d436e0c7505cee722dafa343e5c6c2b290e5e24))

## [2.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@2.0.0) - 2026-11-21

<!-- release-notes: 2.0 -->

This release makes `ooxml-core` safe to point at files you did not write. Every package is opened through one guarded zip reader, and the work a chart, a formula, a collaboration update or a Visio drawing may cost is bounded, so a small crafted file is refused instead of exhausting memory or stalling a load. Digital signatures are now verified, in browsers as well as Node, and every format reports the same `SignatureState`. Large Word saves, Excel recalculation and PowerPoint chart and SmartArt loads are much faster, and the package requires Node.js 22.3 or newer. Upgrade together with the packages under "Released together"; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md) shows the before and after for every breaking change.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to ooxml-core is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-core) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-core)).

### Released together

- [`ooxml-ui` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/ui/CHANGELOG.md): the browser elements and product editors built on this release's models, signatures and limits.
- [`ooxml-mcp` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/mcp/CHANGELOG.md): the combined MCP server that runs `ooxml-core/automation`.
- [Word packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/CHANGELOG.md): `docx-core` (a re-export of `ooxml-core/docx`), the six `docx-*-viewer` bindings and `docx-viewer-mcp`.
- [Excel packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/CHANGELOG.md): `@christophervr/xlsx-core` (a re-export of `ooxml-core/xlsx`), the six Excel bindings and `xlsx-viewer-mcp`.
- [PowerPoint packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/CHANGELOG.md): `pptx-viewer-core` 5.0.0, the React, Vue, Angular and Svelte viewers 5.0.0, `pptx-vanilla-viewer` 4.0.0, `pptx-viewer-mcp` 3.0.0 and `@christophervr/pptx-viewer` 3.0.0, all built on `ooxml-core/pptx`.
- [Visio packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/CHANGELOG.md): `visio-core`, the six `visio-*-viewer` bindings and `visio-viewer-mcp`, built on `ooxml-core/visio`.
- [OpenTeams packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/CHANGELOG.md): the six `openteams-*-viewer` bindings and `openteams-server`, which must move to Teams protocol version 2 with `ooxml-core/teams`.

## [1.54.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.54.1) - 2026-11-18

### Bug Fixes

- **xlsx:** Show the correct icons in the Borders menu ([23f4f70](https://github.com/ChristopherVR/ooxml/commit/23f4f705c859b14cef31e515c893396af67a7886))

## [1.54.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.54.0) - 2026-11-17

### Features

- **text:** Map symbol-font glyphs to their unicode equivalents ([3e3a5ea](https://github.com/ChristopherVR/ooxml/commit/3e3a5eaeb08e945e041d458209515c2e65f029cc))

## [1.53.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.53.1) - 2026-11-17

### Bug Fixes

- **pptx:** Preserve filtered combo chart series ([2b6fce9](https://github.com/ChristopherVR/ooxml/commit/2b6fce99f8d317e9302c86a965c376827593080f))
- **pptx:** No compatibility notice for hidden OLE frames and VML choices ([#301](https://github.com/ChristopherVR/ooxml/issues/301)) ([8449e8b](https://github.com/ChristopherVR/ooxml/commit/8449e8b20046941494f7650a0574bf45674ba15f))

## [1.53.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.53.0) - 2026-11-16

### Features

- **drawingml:** Share the paragraph property codec over element views ([195bdae](https://github.com/ChristopherVR/ooxml/commit/195bdae0d1e2af72a0755b18804060f915de6e49))
- **drawingml:** Type the text warp in the body codec ([1164b67](https://github.com/ChristopherVR/ooxml/commit/1164b672d3b4cf5fac17feb135631530e94f1682))
- **diagram:** Name the smartart galleries in every locale ([d753545](https://github.com/ChristopherVR/ooxml/commit/d753545c195d57a0a50110f9928d4f40a412ef93))
- **ui:** Draw smartart 3d and scene cameras approximately in svg ([52565c8](https://github.com/ChristopherVR/ooxml/commit/52565c8c66f67fd089c2d819094d4fcb78a29d43))
- **diagram:** Regenerate an office-laid-out smartart cache in place ([c9395f2](https://github.com/ChristopherVR/ooxml/commit/c9395f294579af79eb5987c4933ad79448a09384))
- **chart:** Paint picture fills and file new pictures under pending ids ([b359dfc](https://github.com/ChristopherVR/ooxml/commit/b359dfca38afeb100a157eba82bfcfacda2d1b57))
- **docx:** Read, paint and save chart picture fills ([f61b254](https://github.com/ChristopherVR/ooxml/commit/f61b254dedbe0c24b2dec435e2cbcc3bdcc780b7))
- **xlsx:** Paint and save chart picture fills ([1ab86c5](https://github.com/ChristopherVR/ooxml/commit/1ab86c50821dc191bd76f2e70910218fef1aa634))
- **pptx:** Edit error bars in the chart Format pane ([9dddc65](https://github.com/ChristopherVR/ooxml/commit/9dddc65d545db3aa8dd37481dabd010fb59a3644))
- **chart:** Mirror, crop and scale-stack picture fills ([01ac157](https://github.com/ChristopherVR/ooxml/commit/01ac1572c52b084478ad0ea101278e3ebe20ff9f))
- **pptx:** Edit trendlines in the chart Format pane ([1a10b04](https://github.com/ChristopherVR/ooxml/commit/1a10b048cc53a0d412d3fb110cdf53bbd6bf9c44))
- **pptx:** Save chart group flags through the shared writer ([430503f](https://github.com/ChristopherVR/ooxml/commit/430503fc2a2d645d934eb11e75418597f157f6b3))
- **pptx:** Save the chart gridline flag through the shared writer ([a89c380](https://github.com/ChristopherVR/ooxml/commit/a89c380c6843326b4a1bd197e75cb6a0f70248c6))
- **pptx:** Save a series number format through the shared writer ([c2ce3aa](https://github.com/ChristopherVR/ooxml/commit/c2ce3aaba78a30ad28bf16b6037cf3236f2892be))
- **chart:** Save chart part settings through the shared writer ([9bf9ce4](https://github.com/ChristopherVR/ooxml/commit/9bf9ce4b7faa764a8e727aed4ad5f5a839d103af))
- **chart:** Save chart filter edits through the shared writer ([9d24971](https://github.com/ChristopherVR/ooxml/commit/9d2497101309afb3ae6e8dc2fdd60df8fdd73eac))
- **chart:** Combine horizontal bars and xy series per series ([8b78500](https://github.com/ChristopherVR/ooxml/commit/8b78500a5092b5278dad0cda50e4b5e0052a8f2b))
- **chart:** Insert pareto, map and every chartex family in office hosts ([b7c5c20](https://github.com/ChristopherVR/ooxml/commit/b7c5c2050830092620b01fc2fe58d895024a0693))
- **chart:** Author chartex axes, series names, bins and map options ([ae90807](https://github.com/ChristopherVR/ooxml/commit/ae9080702e26cd5e291068fb46c895790d45b888))

### Bug Fixes

- **pptx:** Keep authored theme slot colours when a theme is rewritten ([2df1ccc](https://github.com/ChristopherVR/ooxml/commit/2df1ccc5c833b768b10245c974fdaa1aa12ed3d4))
- **diagram:** Translate the smartart 3d render notes in every locale ([a5f30d3](https://github.com/ChristopherVR/ooxml/commit/a5f30d3ab5686615a8e03a4823c291346125f2e8))
- **pptx:** Save a series moved to a new secondary axis as its own group ([f88a3f1](https://github.com/ChristopherVR/ooxml/commit/f88a3f14ad749c7c4b90cb750aff8b91dce9a56a))
- **pptx:** Compile the merged chart work under the strict pptx flags ([465b0c6](https://github.com/ChristopherVR/ooxml/commit/465b0c68924b040103bcfb8a3dc4d93333527bd2))
- **pptx:** Import the animation captures json with a json attribute ([918f000](https://github.com/ChristopherVR/ooxml/commit/918f000d1df6f8b823e028d64ec73c82b08b539a))

### Refactor

- **pptx:** Read colour opacity through the shared resolver alpha ([364931a](https://github.com/ChristopherVR/ooxml/commit/364931adfa14f8a9bb570effbc75811b37354578))
- **pptx:** Read gradient fills through the shared drawingml reader ([99291ab](https://github.com/ChristopherVR/ooxml/commit/99291ab5008d833fa189888e8c9c7cc535a58e80))
- **pptx:** Read effects and effect dags through shared drawingml ([25a0d3d](https://github.com/ChristopherVR/ooxml/commit/25a0d3d7b5008e3ce76b608d62eddb1503d2b5b1))
- **pptx:** Read theme matrices and refs through the drawingml model ([3fd6714](https://github.com/ChristopherVR/ooxml/commit/3fd6714204be7c0fd8d9e01dc0fb018a8d0519c0))
- **pptx:** Read theme view opacity, 3d and table refs via drawingml ([4f1e65b](https://github.com/ChristopherVR/ooxml/commit/4f1e65ba6c69867e620b1fb847720a0be739468d))
- **pptx:** Read and write paragraph properties through drawingml ([76f2244](https://github.com/ChristopherVR/ooxml/commit/76f2244da3902a76907d8a493ce232a7e44241a8))
- **drawingml:** Share the run property codec over element views ([785551d](https://github.com/ChristopherVR/ooxml/commit/785551d8acbaa2758c7b9efea3f6864137c0fa3a))
- **pptx:** Read and write run properties through drawingml ([b61b34a](https://github.com/ChristopherVR/ooxml/commit/b61b34a1bd61f1ef0b3190ea39610f6bf1c70e12))
- **drawingml:** Share the body property codec over element views ([7fb078e](https://github.com/ChristopherVR/ooxml/commit/7fb078e5ef4f809628cf5e2f5aeacc2bbe1874f8))
- **pptx:** Read and write body properties through drawingml ([3e8b4bd](https://github.com/ChristopherVR/ooxml/commit/3e8b4bda274e920184e3cd9b68b863ba8e8fe5c5))
- **drawingml:** Share the a:ln field reader over node views ([9c2636d](https://github.com/ChristopherVR/ooxml/commit/9c2636dd12197175c4aa6665ca680c571077da05))
- **pptx:** Read run effects, gradients and outlines via drawingml ([fe76bc6](https://github.com/ChristopherVR/ooxml/commit/fe76bc64e650fc3f26f8bccd57c2b92daff88590))
- **pptx:** Read text warp, cell anchors and drawing text via codecs ([d5207ce](https://github.com/ChristopherVR/ooxml/commit/d5207ce8fd73ea3f9a2f1854828f4ad027c4dedc))
- **pptx:** Compile core/geometry, core/color and smartart-layouts strict ([d3cb94d](https://github.com/ChristopherVR/ooxml/commit/d3cb94d9ef79383a333f6a63597642e7ac2bf469))
- **pptx:** Compile core/ppt strict ([db4f9c0](https://github.com/ChristopherVR/ooxml/commit/db4f9c0f7edf1034b26641e9f0487d6e8fcc3317))
- **pptx:** Admit undefined where pptx code clears optional fields ([d3faa89](https://github.com/ChristopherVR/ooxml/commit/d3faa89951f7b15c0621a3544d404b4368c3388a))
- **pptx:** Narrow in-range indexed reads and widen chart edit inputs ([757754f](https://github.com/ChristopherVR/ooxml/commit/757754fa7979dc0e59f3db944718419960cd026d))
- **pptx:** Narrow guarded reads in the model's builders and utils ([5714607](https://github.com/ChristopherVR/ooxml/commit/571460727aa7fcd3b05d6c010faa9792932a8c9f))
- **pptx:** Narrow regex captures and guarded reads across the model ([19f7f76](https://github.com/ChristopherVR/ooxml/commit/19f7f76313b18ee73d016df95fdf2a373e69fb72))
- **pptx:** Finish narrowing the model outside the theme and text code ([ef3a9d2](https://github.com/ChristopherVR/ooxml/commit/ef3a9d255293b584fa08fb8adcb385c914265adb))
- **pptx:** Compile core/services strict ([9d470e1](https://github.com/ChristopherVR/ooxml/commit/9d470e1eda570bf462f5a2ffb0c898af1c7fdaf0))
- **pptx:** Admit undefined on element fields the parsers leave unset ([17310e9](https://github.com/ChristopherVR/ooxml/commit/17310e98bd9ba769993a6be178fc55b1320dbf98))
- **pptx:** Clear the model's last strict errors ([5477ffe](https://github.com/ChristopherVR/ooxml/commit/5477ffeba42b0c5540feef86519f14cdb615b28d))
- **pptx:** Compile the pptx model strict ([113c67d](https://github.com/ChristopherVR/ooxml/commit/113c67da2bd96eb12fa0adf4b537c2189d57540b))
- **pptx:** Compile cli, editor/ai and editor/loader strict ([746b7ae](https://github.com/ChristopherVR/ooxml/commit/746b7aeb66e9a4f0916deb1b750541c1357b18e1))

### Documentation

- Record PowerPoint trendlines and the closed picture paint gaps ([57e8d70](https://github.com/ChristopherVR/ooxml/commit/57e8d70189980781d4dc2fc0a1705b3e1580fdd0))

### Testing

- **chart:** Check analysis and picture fill saves natively ([e05f7ce](https://github.com/ChristopherVR/ooxml/commit/e05f7ce340bd8e3c670e6d5241c7a3c6e16e5315))
- **docx:** Record the new chartex and units exports in the public surface ([cd4a970](https://github.com/ChristopherVR/ooxml/commit/cd4a9702d2cdcb56a0b5bbf14f38d1db7d18d7a7))

### Styling

- **pptx:** Format the merged round and drop an unused binding ([87c07ce](https://github.com/ChristopherVR/ooxml/commit/87c07ce22ca1570a3e21ae77aaa1389aca354c90))

### Dependencies

- **deps:** Take the open dependency updates in one change ([8eab074](https://github.com/ChristopherVR/ooxml/commit/8eab0749af462b944cda96a92e723132e9031f7a))

## [1.52.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.52.0) - 2026-11-16

### Features

- **drawingml:** Apply every colour transform in the shared resolver ([6c5e659](https://github.com/ChristopherVR/ooxml/commit/6c5e6597c78afee9000cb393b4d2d5bbc81f3a68))
- **diagram:** Write quick-style 3d into generated smartart caches ([78b5628](https://github.com/ChristopherVR/ooxml/commit/78b5628982ddb73a13236a02ea102d21b6148622))
- **diagram:** Add office's built-in smartart colour and style catalogue ([5f6945c](https://github.com/ChristopherVR/ooxml/commit/5f6945c6d368338cb2ce30b8fda7207ffc4dc4a2))
- **pptx:** Save built-in smartart colour and style definitions ([a7118e2](https://github.com/ChristopherVR/ooxml/commit/a7118e28626f32038a1c96375cdb649c9df11412))
- **chart:** Move stacked end series to a secondary axis ([18939eb](https://github.com/ChristopherVR/ooxml/commit/18939eb3109ec15b29e5009a69c2226a4dd071c5))
- **chart:** Share chart picture fill relationship allocation ([d4eae7a](https://github.com/ChristopherVR/ooxml/commit/d4eae7a7d86fd6cf610173c65ea259adf4db343e))
- **chart:** Edit several trendlines and custom error-bar sources ([cb341f8](https://github.com/ChristopherVR/ooxml/commit/cb341f80f00f10f7a44fc3cc012efb2a3cdf6b6c))
- **pptx:** Save chart group subtype edits through the shared writer ([66db72e](https://github.com/ChristopherVR/ooxml/commit/66db72e3f4cf4fefa2430c64a4740982098ab0d9))
- **chart:** Admit scatter series in category-axis combinations ([0469d25](https://github.com/ChristopherVR/ooxml/commit/0469d25693629d057c16b28cfda468e37fbc2a15))

### Bug Fixes

- **pptx:** Name the chartex custom label refusal ([ccafe0c](https://github.com/ChristopherVR/ooxml/commit/ccafe0cbc43e8d34be1f85e11a1ce9f127bb0e33))
- **pptx:** Save the slide background fill flag a shape edit sets ([ab35ea5](https://github.com/ChristopherVR/ooxml/commit/ab35ea5704ede2c49ca5cceaa624b11c6925c246))

### Refactor

- **pptx:** Move zip limits and svg rasterizer type into leaf modules ([30751d6](https://github.com/ChristopherVR/ooxml/commit/30751d6d5d1bc052eb10233b66bf70174d8f0392))
- **pptx:** Compile node, signature-node, openxml and types strict ([c0afa3d](https://github.com/ChristopherVR/ooxml/commit/c0afa3da90528b6ed91cea8f5b8cb81cdee52b00))
- **pptx:** Resolve colour choices through the drawingml resolver ([6c765f5](https://github.com/ChristopherVR/ooxml/commit/6c765f5fbe0baacfc0ac2ba03fdf4531aa1f9b85))
- **pptx:** Read theme colour and font schemes through drawingml ([e55830a](https://github.com/ChristopherVR/ooxml/commit/e55830a23222c1dbea1094f9235fc172510f6e2e))

### Testing

- **pptx:** Accept self-closing chart subtype elements ([ff2022c](https://github.com/ChristopherVR/ooxml/commit/ff2022ca8ba812606bc0e828295300839ede33a2))

## [1.51.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.51.1) - 2026-11-15

### Bug Fixes

- **ui:** Keep cjk text in vector pdf export as a picture with text ([a3a5072](https://github.com/ChristopherVR/ooxml/commit/a3a5072c420c715b6a647117d6d9cfe670b570db))

## [1.51.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.51.0) - 2026-11-15

### Features

- **text:** Decode font embedding permissions from os/2 fstype ([a32b9ed](https://github.com/ChristopherVR/ooxml/commit/a32b9eda03739888963d9a9903b660527aeeac5b))
- **pptx:** Honour embedded font licence permissions ([697ccba](https://github.com/ChristopherVR/ooxml/commit/697ccba093e0da0030c305349d65e209fb0a8316))
- **drawingml:** Convert clipboard html into bounded drawingml paragraphs ([4644756](https://github.com/ChristopherVR/ooxml/commit/4644756370cb5a742a597376d09644c4b79a7190))
- **pptx:** Keep table cell runs when a cell is edited ([13daace](https://github.com/ChristopherVR/ooxml/commit/13daace71d593139932e395064436a7c71ce780e))
- **docx:** Size autofit table columns from their content ([a997b30](https://github.com/ChristopherVR/ooxml/commit/a997b302139b741612c2f54bda56190ea1b393d7))
- **docx:** Place floating tables and wrap text around them ([0a1a129](https://github.com/ChristopherVR/ooxml/commit/0a1a12948bb15c1392f0b4e07d4ee6ba929359c4))
- **text:** Add word's kinsoku line-start and line-end sets ([8845736](https://github.com/ChristopherVR/ooxml/commit/8845736eeefd28dff9e6df329e6ab0296e8a8253))
- **docx:** Apply kinsoku when laying out east asian paragraphs ([b3c1d6f](https://github.com/ChristopherVR/ooxml/commit/b3c1d6f68b2261b808bcda0df16af3750b7d0c70))
- **text:** Add east asian and western automatic spacing rules ([d2a8e85](https://github.com/ChristopherVR/ooxml/commit/d2a8e856f4b2ed0548e00cea90d2aaae80c46988))
- **docx:** Space east asian text from western letters and digits ([6a412f4](https://github.com/ChristopherVR/ooxml/commit/6a412f4d3d08760d077c856d361bfa0bea6c9c75))
- **text:** Add line breaks inside thai, lao, khmer and myanmar text ([955e062](https://github.com/ChristopherVR/ooxml/commit/955e062bf57c3d783ff556e4d7c23695ffeef73b))
- **text:** Add word's hanging line-end punctuation sets ([b7ca04b](https://github.com/ChristopherVR/ooxml/commit/b7ca04bb0285e75918b9a5ce615d6f9908488089))
- **docx:** Hang line-end punctuation in justified east asian text ([41fee7e](https://github.com/ChristopherVR/ooxml/commit/41fee7ef91ab6a2c22a6b38b2ce3c1e446cb71e3))
- **docx:** Compute docproperty field results ([85cbc00](https://github.com/ChristopherVR/ooxml/commit/85cbc009104b91bb09031d014f30125d4f9702bf))
- **docx:** Compute autonum, autonumlgl and autonumout fields ([cb94ef8](https://github.com/ChristopherVR/ooxml/commit/cb94ef859e097231d0c584153bf82b31674ff369))
- **docx:** Compute listnum fields with the list counters ([26f0e56](https://github.com/ChristopherVR/ooxml/commit/26f0e56c5b5cbaf57d773f539906a990c3577b63))
- **docx:** Compute symbol field results ([523d249](https://github.com/ChristopherVR/ooxml/commit/523d249ded6aecbb4097f623ba25937c0ebef4ea))
- **docx:** List the stories find searches in word's order ([8bd43d1](https://github.com/ChristopherVR/ooxml/commit/8bd43d1f26821e068ba120426f8ac7013022d191))
- **docx:** Read the html word puts on the clipboard ([b120499](https://github.com/ChristopherVR/ooxml/commit/b120499fd40737874002dd1fbfbc000b8bb97c57))
- **ui:** Paste word lists, styles and run formatting as word does ([e618081](https://github.com/ChristopherVR/ooxml/commit/e6180814fb56aa41d0a305d53b9f37184dc7fded))
- **docx:** Crop pictures and change their text wrapping ([92468fb](https://github.com/ChristopherVR/ooxml/commit/92468fb81b0919c1076ae1354251284b4cba98ca))
- **ui:** Crop pictures and choose their text wrapping in word ([acb90d5](https://github.com/ChristopherVR/ooxml/commit/acb90d570de35e968dfaad5984235d5f3c035a8a))
- **docx:** Follow tel and ftp hyperlinks on ctrl+click ([165b2f9](https://github.com/ChristopherVR/ooxml/commit/165b2f943306bf52f296573734d8abdeb19c4cb2))
- **docx:** Convert footnotes and endnotes ([33e6d17](https://github.com/ChristopherVR/ooxml/commit/33e6d174072b096459d5ca398d2a77c0a9e45ed5))
- **docx:** Add picture watermarks ([61acdd1](https://github.com/ChristopherVR/ooxml/commit/61acdd1a2980be32958a9ba1486f5a52f74e5f71))
- **docx:** Inspect and remove document information as word does ([16e3356](https://github.com/ChristopherVR/ooxml/commit/16e33566099daa258e6f3f213ba65414b38d29e7))
- **docx:** Model tracked table row insertions and deletions ([9fe93f7](https://github.com/ChristopherVR/ooxml/commit/9fe93f77dc57cf9f238a0d5cd99b1fad26e85f12))
- **docx:** Compare documents into tracked changes ([be31abf](https://github.com/ChristopherVR/ooxml/commit/be31abf245e0b0f0e0632c3c0a2631127d5b74d7))

### Bug Fixes

- **pptx:** Keep a copied withheld embedded font part on save ([533b3f4](https://github.com/ChristopherVR/ooxml/commit/533b3f41e20722dfa0ef6f3723eddd081dc7b9b6))
- **drawingml:** Type pasted html bullets for exact optional properties ([1657f9b](https://github.com/ChristopherVR/ooxml/commit/1657f9bc334727aa2e00c2908729b981045ffec5))
- **drawingml:** Spell pasted html entities and markers as code points ([936c2bc](https://github.com/ChristopherVR/ooxml/commit/936c2bc9a86037b00b9ffd5a840a8944efbbc0a7))
- **pptx:** Autocorrect, format off and ctrl+v for rich table cells ([73c3358](https://github.com/ChristopherVR/ooxml/commit/73c3358018687d031d7664135bf23e0abbeaa454))
- **pptx:** Keep run markup when an edited table cell is saved ([5d6faae](https://github.com/ChristopherVR/ooxml/commit/5d6faae0d06ce029adfb8af41616180612e66720))
- **docx:** Resolve table cell margins through the table style chain ([e2c1974](https://github.com/ChristopherVR/ooxml/commit/e2c19740c4ddfb2d652dbcdf723e6b9747748489))
- **docx:** Wrap long thai, lao, khmer and myanmar runs ([1e616c0](https://github.com/ChristopherVR/ooxml/commit/1e616c022ab15124de2f94edb46a1915c5796463))
- **text:** Correct the chinese hanging punctuation sets ([94719b6](https://github.com/ChristopherVR/ooxml/commit/94719b6431c9957d8cc3043c6e309b613ec89159))
- **docx:** Keep east asian paragraph toggles through the editor ([5c89de1](https://github.com/ChristopherVR/ooxml/commit/5c89de178b7434903583ba1d93c9d6abfcdbcfcc))
- **docx:** Keep docproperty results that name no property ([7d9d938](https://github.com/ChristopherVR/ooxml/commit/7d9d938869b2250648c38e8bb44686d3a0af4ea8))
- **docx:** Follow more of word's autonum and listnum counting ([df01245](https://github.com/ChristopherVR/ooxml/commit/df0124589683ef783e04d58364f6391c18e11d49))
- **docx:** Search headers and footers right after the main document ([5964555](https://github.com/ChristopherVR/ooxml/commit/59645558ede4e0987d8b8bf16e728750cc5aafe4))
- **ui:** Leave pasted normal paragraphs unstyled and test the save ([5c5914f](https://github.com/ChristopherVR/ooxml/commit/5c5914f93a106bd0ab69bf3034b1f0646b047105))
- **docx:** Keep document information out of collaboration rooms ([ccbe8de](https://github.com/ChristopherVR/ooxml/commit/ccbe8de00dc8ebe1cbf07c0f1158dc557962e5f0))
- **docx:** Read and write deleted field codes as w:delInstrText ([8badb55](https://github.com/ChristopherVR/ooxml/commit/8badb55a9a5f20b20840b1a0322626220cb64613))
- **docx:** Remove an emptied paragraph before a table on accept ([4f7b5f0](https://github.com/ChristopherVR/ooxml/commit/4f7b5f0eaf6e7a764ae0c4835db2b526fcf03723))
- **docx:** Keep compared tables and paragraphs writable ([12069dc](https://github.com/ChristopherVR/ooxml/commit/12069dc720a1edc99f385a17e7fb7226a70b3aa5))
- **docx:** Start compared spans at sentences, isolate whole paragraphs ([8cb50e6](https://github.com/ChristopherVR/ooxml/commit/8cb50e64c8929d75f293b8adaab4a51ef5d928f1))
- **ui:** Show the cell margins a table inherits in the table dialogs ([d579c88](https://github.com/ChristopherVR/ooxml/commit/d579c88429fe7bd12f5526c65c057c9144557318))
- **docx:** Clear docproperty values when inspect removes properties ([a9a5454](https://github.com/ChristopherVR/ooxml/commit/a9a5454577b6396723578ae0a147ee3a98717c16))
- **docx:** Scan word clipboard html without backtracking regexes ([811cf0b](https://github.com/ChristopherVR/ooxml/commit/811cf0b7d7f87109848fadd9d875136e0f08ac13))
- **text:** Strip clipboard html tags and comment markers without regexes ([9ea6819](https://github.com/ChristopherVR/ooxml/commit/9ea6819dd301778bbe764f09b45beac589069d0d))

### Refactor

- **docx:** Read layout compatibility through one profile ([d447f11](https://github.com/ChristopherVR/ooxml/commit/d447f1198027509475f395cd5dde26007a1257ca))

### Testing

- **docx:** Record autofit tables whose grid matches their widths ([d4ae742](https://github.com/ChristopherVR/ooxml/commit/d4ae7420d03a100ab8db5590f2a14c5318e46d93))
- **docx:** Refresh the docx public surface snapshot ([2a39f4c](https://github.com/ChristopherVR/ooxml/commit/2a39f4cac524b08dbe37dcad7b9e54cf6d91a8d1))

## [1.50.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.50.2) - 2026-11-14

### Bug Fixes

- **pptx:** Stand in for more office fonts with measured look-alikes ([c85e448](https://github.com/ChristopherVR/ooxml/commit/c85e44819ea377585d68aee721e5006991f294b8))

## [1.50.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.50.1) - 2026-11-14

### Bug Fixes

- **pptx:** Hydrate images from newly requested layouts ([f5ba096](https://github.com/ChristopherVR/ooxml/commit/f5ba096640c2a600b1d0fae45ba177f67063b015))
- **pptx:** Preserve template edits after SVG hydration ([cf42b05](https://github.com/ChristopherVR/ooxml/commit/cf42b0524aeeae9965ca51c92c4019c29db09051))
- **deps:** Load embedded CFF fonts in Safari with mtx-decompressor 1.8.1 ([f09f1c2](https://github.com/ChristopherVR/ooxml/commit/f09f1c2a4bd604c9ec5a4c36dee41a07bade1bf7))
- **pptx:** Stand in for aptos with its measured look-alike ([f276739](https://github.com/ChristopherVR/ooxml/commit/f2767394ceff3a6a1d291f34e43fced2a6a4c2a2))
- **pptx:** Request the aptos look-alike bold at weight 650 ([a93f4d8](https://github.com/ChristopherVR/ooxml/commit/a93f4d8fcf6c09d96deb4d69664e5a5527894091))

## [1.50.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.50.0) - 2026-11-13

### Features

- **pptx:** Offer supported font weight variants ([#280](https://github.com/ChristopherVR/ooxml/issues/280)) ([c66bb54](https://github.com/ChristopherVR/ooxml/commit/c66bb54b85a8165969f6e4a6549ddd53b00fcc09))
- **xlsx:** Host-owned context menus and workflow operations ([18854c4](https://github.com/ChristopherVR/ooxml/commit/18854c444095dfaea70f087f3c868211316436a7))
- **xlsx:** Make replace validation configurable ([093f478](https://github.com/ChristopherVR/ooxml/commit/093f4782640506ab8274134f70ad4abb8a2e4e50))
- **pptx:** Host operations for protection, properties, fonts and signatures ([6bb4c28](https://github.com/ChristopherVR/ooxml/commit/6bb4c28a12b00e709aec5daf3a679910915bf98a))

### Bug Fixes

- **pptx:** Preserve slide zoom when saving tool edits ([#282](https://github.com/ChristopherVR/ooxml/issues/282)) ([7af7b5e](https://github.com/ChristopherVR/ooxml/commit/7af7b5ea3c9d4c5c30aefe7ccfb9c5955058fabb))

### Documentation

- Correct outdated statements across the repository ([6ea98f5](https://github.com/ChristopherVR/ooxml/commit/6ea98f59c35894f7c2dc3e1037d82b17a482a80c))

## [1.49.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.49.0) - 2026-11-12

### Features

- **pptx:** Add rich table cells, custom geometry and new chart parts ([#278](https://github.com/ChristopherVR/ooxml/issues/278)) ([d6c6786](https://github.com/ChristopherVR/ooxml/commit/d6c6786b56b4642eaec1af6c78cd21a067eb0c17))

### Bug Fixes

- **chart:** Offer only the label positions a chart group accepts ([c6894c9](https://github.com/ChristopherVR/ooxml/commit/c6894c9b2bda96dc49b77a0a9e76b48e9903f2bd))

## [1.48.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.48.1) - 2026-11-09

### Dependencies

- **deps:** Merge dependabot development group and jsdom 31 ([eb65de6](https://github.com/ChristopherVR/ooxml/commit/eb65de67a495cbd4d775c995d5ac25f08322fbf9))
- **deps:** Bump the production-minor-and-patch group with 25 updates ([4046ca3](https://github.com/ChristopherVR/ooxml/commit/4046ca399665d485da35696889c0212cc6526f63))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 15 updates ([f9d1598](https://github.com/ChristopherVR/ooxml/commit/f9d15981d99b0dee22754c9711ed1755ae5d666a))

## [1.48.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.48.0) - 2026-11-08

### Features

- **pptx:** Accept text body options and rich text on new shapes ([#264](https://github.com/ChristopherVR/ooxml/issues/264)) ([c7d0111](https://github.com/ChristopherVR/ooxml/commit/c7d011174aa101665eb48d8783bdb38cb0969fe6))
- **pptx:** Add picture fills, links, shared media and SVG pictures to new elements ([05ceae1](https://github.com/ChristopherVR/ooxml/commit/05ceae1f210c431fab83f2a5abda90170da0a285))

### Styling

- **pptx:** Format the merged picture and link changes ([6952819](https://github.com/ChristopherVR/ooxml/commit/69528198578f5541380c168f2ee145808abf21f2))

## [1.47.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.47.0) - 2026-11-08

### Features

- **pptx:** Save effects of new pictures and keep a:extLst last ([#259](https://github.com/ChristopherVR/ooxml/issues/259)) ([9bf2a22](https://github.com/ChristopherVR/ooxml/commit/9bf2a2249d9276ad7ad6ae8d8bc201bd7f48c349))
- **pptx:** Accept app properties when creating a presentation ([#263](https://github.com/ChristopherVR/ooxml/issues/263)) ([78b3c1b](https://github.com/ChristopherVR/ooxml/commit/78b3c1b9a4be4e18f2e8bef06e3764f214f62872))

## [1.46.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.46.0) - 2026-11-07

### Features

- **pptx:** Write structured slide gradient backgrounds ([#262](https://github.com/ChristopherVR/ooxml/issues/262)) ([5b861d9](https://github.com/ChristopherVR/ooxml/commit/5b861d9265b8c4d8020f8550212185b0b9244a77))
- **chart:** Add literal data and a minimal profile to new chart parts ([#261](https://github.com/ChristopherVR/ooxml/issues/261)) ([243281f](https://github.com/ChristopherVR/ooxml/commit/243281f7b1590644243a05cac93f403eafa8118a))
- **pptx:** Add a fixedDate save option for reproducible output ([#260](https://github.com/ChristopherVR/ooxml/issues/260)) ([7d112d4](https://github.com/ChristopherVR/ooxml/commit/7d112d4bc7a2759f0850c246e9183261ef3c02a4))

## [1.45.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.45.0) - 2026-11-07

### Features

- **pptx:** Build SDK tables with widths, fills and dashed borders ([#258](https://github.com/ChristopherVR/ooxml/issues/258)) ([d19dce5](https://github.com/ChristopherVR/ooxml/commit/d19dce5bb3f457bc01511b6de79fc3d1a3122cc1))

### Bug Fixes

- **pptx:** Keep the shared style of rich text segments on save ([#256](https://github.com/ChristopherVR/ooxml/issues/256)) ([41f12b1](https://github.com/ChristopherVR/ooxml/commit/41f12b180b43be6173999386b96463af5d4ed570))
- **pptx:** Keep the model and part in step when a series is recoloured ([#257](https://github.com/ChristopherVR/ooxml/issues/257)) ([9a4ee24](https://github.com/ChristopherVR/ooxml/commit/9a4ee24bc23e6c7a029ddf3c7574e87ce88fbc26))

## [1.44.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.44.0) - 2026-11-07

### Features

- **ui:** Start document webfonts while the file parses ([b26b5e4](https://github.com/ChristopherVR/ooxml/commit/b26b5e4a5aa141c4311dad9ccd4f074f0d768515))
- **ui:** Add a trust center font toggle to word, excel and visio ([911ad27](https://github.com/ChristopherVR/ooxml/commit/911ad27252f8de09c97c66bdfd57a24a995af47a))

## [1.43.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.43.0) - 2026-11-07

### Features

- **text:** Share the webfont fallback with word, excel and visio ([296264b](https://github.com/ChristopherVR/ooxml/commit/296264b25560c6cd274bf5df62e94300783ef6bb))

## [1.42.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.42.0) - 2026-11-06

### Features

- **drawingml:** Share powerpoint's measured dash patterns ([9c36464](https://github.com/ChristopherVR/ooxml/commit/9c364649697f675ecea811c807188cb083c91078))
- **drawingml:** Model PowerPoint's path="shape" gradient field ([afc2c2e](https://github.com/ChristopherVR/ooxml/commit/afc2c2e5243c859b71516e7aa921eac5f287ae0c))

### Bug Fixes

- **geometry:** Reconstruct swooshArrow's guide chain from PowerPoint ([f427d84](https://github.com/ChristopherVR/ooxml/commit/f427d84088235985b4fbf1a681cc3bcaab84fdf0))
- **geometry:** Draw actionButtonHelp's question mark with elliptical arcs ([01275f1](https://github.com/ChristopherVR/ooxml/commit/01275f191ab8a1e0a19c52e9322b477084718bd2))
- **geometry:** Shade the scroll curl with the measured swirl, not discs ([1e3d8f9](https://github.com/ChristopherVR/ooxml/commit/1e3d8f93f777031900f8de7fdcd79c7e7a479dd4))
- **pptx:** Read adj1 of the wave and pour text warps and write it back ([90f407a](https://github.com/ChristopherVR/ooxml/commit/90f407afc7726fde72f52fc93a9b6e0adf57df36))
- **pptx:** Persist canvas size changes from automation ([#252](https://github.com/ChristopherVR/ooxml/issues/252)) ([e9b76d4](https://github.com/ChristopherVR/ooxml/commit/e9b76d47fcb2b3432cefda7f061fc302370320bf))
- **pptx:** Preserve merged cells during table structure edits ([#253](https://github.com/ChristopherVR/ooxml/issues/253)) ([0158dda](https://github.com/ChristopherVR/ooxml/commit/0158dda7f0ad7ba5148dda05f9d7ecc23e468555))
- **ui:** Break lines where powerpoint does when the deck font is missing ([40765e7](https://github.com/ChristopherVR/ooxml/commit/40765e7ac295ca1c6ee4346cd95109fd7be7d951))

### Documentation

- Disclose every outbound request in PRIVACY.md ([eb1810b](https://github.com/ChristopherVR/ooxml/commit/eb1810bd3dd1ede67a8c4872f3fe5daa64472fe1))

### Testing

- **pptx:** Pin transparent outlines and text-box effects from the SDK ([#254](https://github.com/ChristopherVR/ooxml/issues/254)) ([6de0da1](https://github.com/ChristopherVR/ooxml/commit/6de0da1799532dbe4c6f093d93c75a44471f4375))

## [1.41.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.41.0) - 2026-11-06

### Features

- **ui:** Draw the table style effectRef shadow on the table frame ([30b9df8](https://github.com/ChristopherVR/ooxml/commit/30b9df883501814c38d715a3795876bc4b7c97e3))

### Bug Fixes

- **ui:** Lay missing legacy East Asian fonts out on their named metrics ([adec110](https://github.com/ChristopherVR/ooxml/commit/adec11017ea2b59b0bb78248752c7ee2dac74e38))
- **geometry:** Follow ecma-376 for curvedConnector3, 4 and 5 ([fb6b33f](https://github.com/ChristopherVR/ooxml/commit/fb6b33f867882e8ffd8617694977a45fd120d375))
- **pptx:** Resolve an absolute layout-to-master relationship target ([03ed692](https://github.com/ChristopherVR/ooxml/commit/03ed692a1367546d7a92bccbf03fce01bdf16f86))
- **ui:** Match PowerPoint table style fills, double lines and tblBg span ([a30f8ca](https://github.com/ChristopherVR/ooxml/commit/a30f8ca02ef08ed6e056afec123d89add435c444))
- **geometry:** Match PowerPoint for about 55 preset shapes ([97f99e1](https://github.com/ChristopherVR/ooxml/commit/97f99e1ea2dc603684870a41905203bf341cf420))
- **text:** Lay missing Office fonts out on their own metrics ([83c4f02](https://github.com/ChristopherVR/ooxml/commit/83c4f029a0c2975e62ca1ae7a50f5f58f13ad732))
- **ui:** Stop flowing a:linkedTxbx text, as PowerPoint ignores it ([2eeabbb](https://github.com/ChristopherVR/ooxml/commit/2eeabbbebfdd5e9f9a4d11848f3e655efe906ea8))
- **geometry:** Rebuild the three circular arrows on the ECMA guide chain ([d3b7a1e](https://github.com/ChristopherVR/ooxml/commit/d3b7a1e9e196ef50b87dbe37289d35181a49e1f6))
- **geometry:** Rebuild ribbon, ribbon2, ellipse ribbons, left-right ribbon ([5a75fe1](https://github.com/ChristopherVR/ooxml/commit/5a75fe1a5bfef83e63105ce0a52e808e5212cf0c))
- **geometry:** Rebuild verticalScroll, horizontalScroll and funnel ([b14f7f2](https://github.com/ChristopherVR/ooxml/commit/b14f7f2b1ab9d030c09ba7e36d91172140635c34))
- **geometry:** Correct irregularSeal2, magnetic disk and multidocument ([60783a8](https://github.com/ChristopherVR/ooxml/commit/60783a8fdd0c99a54c9538d654def571d368bf97))
- **geometry:** Draw action button glyphs and fix cube and bevel shading ([6b7801f](https://github.com/ChristopherVR/ooxml/commit/6b7801fe2c4777dbf928300991d5dda5fd232562))
- **ui:** Paint gradients the way PowerPoint does and fix blank rect path ([0f1e8d8](https://github.com/ChristopherVR/ooxml/commit/0f1e8d877e87edeae94bbb59890a078ca581cbc6))

## [1.40.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.40.0) - 2026-11-06

### Features

- **embedding:** Report save progress and skip downloads on metadata-only changes ([96a18ba](https://github.com/ChristopherVR/ooxml/commit/96a18ba5327ead51bb281dd1516273190049b17d))
- **ui:** Show save progress in Word, Excel and Visio ([8d137ef](https://github.com/ChristopherVR/ooxml/commit/8d137ef733febe5b1b3ab21cae4799ec8a86fb88))

### Bug Fixes

- **pptx:** Render format-encoded datetime fields, share one date engine ([8734d72](https://github.com/ChristopherVR/ooxml/commit/8734d727d79b29cebba70866fc6837a73387a023))
- **pptx:** Keep trailing line breaks after grouped runs ([369af79](https://github.com/ChristopherVR/ooxml/commit/369af7900b301fdefcff1a8e5f2962e4f198eb29))

### Performance

- **embedding:** Upload onedrive files in one request by default ([eff9e93](https://github.com/ChristopherVR/ooxml/commit/eff9e93cc99cd36bf2682070c12984ffb8d5c358))

## [1.39.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.39.1) - 2026-11-05

### Bug Fixes

- **pptx:** Read a text shadow without alpha as opaque ([2bd02f4](https://github.com/ChristopherVR/ooxml/commit/2bd02f4a0af3dd94728b0598885c05be6b59b73f))

## [1.39.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.39.0) - 2026-11-05

### Features

- **embedding:** Add the cloud file provider contract ([6b6c4f1](https://github.com/ChristopherVR/ooxml/commit/6b6c4f10569d238322060ec16bcb25bd34285530))
- **embedding:** Browse onedrive files through a cloud file provider ([d0bda88](https://github.com/ChristopherVR/ooxml/commit/d0bda883c339cf5f59c5a8ed2f5ba45289295479))
- **xlsx:** Open workbooks from cloud places in File > Open ([f1b19e4](https://github.com/ChristopherVR/ooxml/commit/f1b19e495f8ac1fe43ed1a540f76ce5c6cbc2710))
- **site:** Browse and open onedrive files in the office app ([0408ef9](https://github.com/ChristopherVR/ooxml/commit/0408ef96779bf24d25073df25a9e5d6491a8fb17))
- **visio:** Open drawings from cloud file providers ([f7563e7](https://github.com/ChristopherVR/ooxml/commit/f7563e70c8fbdb2475d7b211b94bf278b590de8c))
- **site:** Explain onedrive save conflicts in a details section ([43431d4](https://github.com/ChristopherVR/ooxml/commit/43431d41399d849c8e8ac0c40619d44c23e00532))
- **collab:** Add the share form, invitation and join logic ([13b53f4](https://github.com/ChristopherVR/ooxml/commit/13b53f4b4e5d0a7dc8616b61c6e77d18d04d5111))
- **ui:** Share from one dialog in word, excel and visio ([c36da27](https://github.com/ChristopherVR/ooxml/commit/c36da27f78682049403978e2856f7030bdfbb358))
- **embedding:** Let hosts replace or disable the onedrive provider merge ([d14bf8a](https://github.com/ChristopherVR/ooxml/commit/d14bf8acbb0266034c29e780e3eb738f0751a5eb))
- **ui:** Show connected services on the Word, Excel and Visio Account pages ([0e66d9c](https://github.com/ChristopherVR/ooxml/commit/0e66d9cf6890ebfbced124191bad17bdba2c66b2))

### Bug Fixes

- **embedding:** Open onedrive files whose metadata omits the download url ([b3e4308](https://github.com/ChristopherVR/ooxml/commit/b3e4308895ed917be5813003062858d1e59f8f27))
- **ui:** Ask to discard unsaved changes in an in-app dialog ([58fa17f](https://github.com/ChristopherVR/ooxml/commit/58fa17fd4331ef37c524756f88bb97e719faa0f3))
- **pptx:** Stop warning about unchanged images on every save ([6a3efd9](https://github.com/ChristopherVR/ooxml/commit/6a3efd99b1752755f7ccce42e3c85c1105b0436b))
- **color:** Add straight-alpha resampling for translucent gradient stops ([71dc9cb](https://github.com/ChristopherVR/ooxml/commit/71dc9cbaa163a37c283763ae2a4a78a931845e5b))
- **deps:** Update emf-converter to 4.25.3 ([e51a619](https://github.com/ChristopherVR/ooxml/commit/e51a6192b3a531022b3677753e79b6a015233b9d))
- **embedding:** Save over existing onedrive files the way graph accepts ([a7c8e24](https://github.com/ChristopherVR/ooxml/commit/a7c8e246128f80784403cfbd3c22d3dfecab33ff))
- **pptx:** Measure percentage paragraph spacing against its text size ([08a8f65](https://github.com/ChristopherVR/ooxml/commit/08a8f6509903e784d30753f1e1ac754b8863e3fb))
- **geometry:** Place the pentagon preset's side vertices per the spec ([8f127a5](https://github.com/ChristopherVR/ooxml/commit/8f127a5f9710b36e17b038fe83793aa14b940b58))
- **pptx:** Turn vertically flipped text upside down, never mirror it ([f63671a](https://github.com/ChristopherVR/ooxml/commit/f63671a1217edb2a72f03403ccbc432a494d4a79))

### Performance

- **embedding:** Open onedrive files with one metadata request ([030c189](https://github.com/ChristopherVR/ooxml/commit/030c1890cf765db35076925ed158264ca9e93b28))

## [1.38.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.38.1) - 2026-11-05

### Bug Fixes

- **visio:** Avoid polynomial regexes flagged by code scanning ([07e58bd](https://github.com/ChristopherVR/ooxml/commit/07e58bdb618e7bebdca45989964739cc30ac3db1))
- **visio:** Collapse whitespace in tab stop parsing ([80850a2](https://github.com/ChristopherVR/ooxml/commit/80850a294fd7345fdbc584a41444a973298bbaaa))
- **pptx:** Preserve schema order in snapshot merges ([#245](https://github.com/ChristopherVR/ooxml/issues/245)) ([ad90b70](https://github.com/ChristopherVR/ooxml/commit/ad90b70b7a9024c3e54ec01a7b50ac2e3a2af677))
- **pptx:** Keep custom show hyperlinks in sync ([#246](https://github.com/ChristopherVR/ooxml/issues/246)) ([ce77eb7](https://github.com/ChristopherVR/ooxml/commit/ce77eb7fe06d5d8df08d79cf2016da8f811aaba3))
- **opc:** Merge concurrent core property additions in any order ([2789389](https://github.com/ChristopherVR/ooxml/commit/2789389fa2b26cf4dc84f02e7d231ee0a4d58224))

## [1.38.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.38.0) - 2026-11-04

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))
- **collab:** Merge concurrent onedrive document edits ([194529b](https://github.com/ChristopherVR/ooxml/commit/194529b06c63f994eed5d1d4b7e82759e17a704b))
- **embedding:** Support custom storage providers and merge policies ([ea0dfc7](https://github.com/ChristopherVR/ooxml/commit/ea0dfc79cf08e11d9c9b3ffb52afa9b1b542bc13))

### Testing

- **embedding:** Compare large uploads without deep equality ([5b031d7](https://github.com/ChristopherVR/ooxml/commit/5b031d7c377b3d0679558b59b799304c467c8425))

## [1.37.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.37.1) - 2026-11-03

### Dependencies

- **deps:** Merge node type updates ([#235](https://github.com/ChristopherVR/ooxml/issues/235)) ([ab34b75](https://github.com/ChristopherVR/ooxml/commit/ab34b754d451f73e51b1aa7833de628776ac3726))
- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))
- **deps:** Merge development dependency updates ([#237](https://github.com/ChristopherVR/ooxml/issues/237)) ([448c68d](https://github.com/ChristopherVR/ooxml/commit/448c68db3783efcd646de6258e59f28a971c2170))

### Chores

- **deps-dev:** Bump @types/node ([8dfb9a2](https://github.com/ChristopherVR/ooxml/commit/8dfb9a2a7b40aac3641f927de3ab7fcebc9a42ec))
- **deps-dev:** Bump the development-minor-and-patch group with 7 updates ([e6e7a5e](https://github.com/ChristopherVR/ooxml/commit/e6e7a5e8075087159d1df4608212bea6a98b03ad))

## [1.37.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.37.0) - 2026-10-31

### Features

- **xlsx:** Edit and preserve x14 data validations ([18bfd10](https://github.com/ChristopherVR/ooxml/commit/18bfd104b4873d5ae2de0f36285100ef46a761f1))
- **xlsx:** Edit threaded comment replies with undo ([e6448a5](https://github.com/ChristopherVR/ooxml/commit/e6448a5ffce09bd7f98a8a03d3d24008b3314201))
- **xlsx:** Calculate filterxml with native regression coverage ([3b5f4c7](https://github.com/ChristopherVR/ooxml/commit/3b5f4c74faaa67c76024af81a2773af3bf84f979))
- **visio:** Carry all Shape Data to a promoted Manager Belt ([afab0e7](https://github.com/ChristopherVR/ooxml/commit/afab0e7358b88a82e8940182bf6b84a7304abf38))
- **visio:** Lay out aligned tabs on centred lines and edit tab stops ([79132f1](https://github.com/ChristopherVR/ooxml/commit/79132f1fc64763858de95659e580b9c5480191f9))
- **visio:** Office rotation gallery, profile-lit bevels, projected content ([8248062](https://github.com/ChristopherVR/ooxml/commit/824806234dfa940f5deb896f2cb5584980d67244))
- **visio:** Insert phases and set options on cross-functional charts ([f639460](https://github.com/ChristopherVR/ooxml/commit/f6394602c93d973de6fcb25670a8637084cf8930))
- **visio:** Write data graphics as callout instances of a data graphic master ([a407aa8](https://github.com/ChristopherVR/ooxml/commit/a407aa8c121ffe1d9675858779ac697b7a20766f))

### Bug Fixes

- Preserve signatures and presentation automation edits ([fa89190](https://github.com/ChristopherVR/ooxml/commit/fa891906e4259f481c494aac85e80c0c3835f05a))
- **xlsx:** Persist active sheets and selections on save ([0a8f5d7](https://github.com/ChristopherVR/ooxml/commit/0a8f5d79bb319daa1325dd240cfe5f93bd7caba3))
- **xlsx:** Preserve threaded comment metadata through edits ([fb33d49](https://github.com/ChristopherVR/ooxml/commit/fb33d4940b38c6f970664b7dc35b5be98db36a5e))
- **docx:** Preserve comment formatting and thread identities ([cc7281d](https://github.com/ChristopherVR/ooxml/commit/cc7281d53be48a7c3ea60acb1a9e02e37e6fb04b))
- **docx:** Resolve theme page backgrounds and hsl tints ([56c4ab3](https://github.com/ChristopherVR/ooxml/commit/56c4ab36aaa91bf66558902ba17dd0d1ca51412c))
- **docx:** Preserve comment whitespace and inline characters ([3a257f0](https://github.com/ChristopherVR/ooxml/commit/3a257f05503e76987bbec3824a812d658853017b))
- **visio:** Draw infinite lines in stencil previews ([44a1712](https://github.com/ChristopherVR/ooxml/commit/44a171246f3e0bf23a32ab07cd7eb46da661e696))
- **visio:** Stop a separator inserting itself before itself ([df0566a](https://github.com/ChristopherVR/ooxml/commit/df0566a2b3b0d781821d38ae52cbc2915b850fbe))

### Documentation

- **xlsx:** Identify unsupported external formula services ([6eb4449](https://github.com/ChristopherVR/ooxml/commit/6eb44491f83d0b7cf13f5907eebe8b35249bcc18))

### Styling

- **visio:** Drop an unused data graphic import ([e2812dd](https://github.com/ChristopherVR/ooxml/commit/e2812dd15e2ecc3ca17e4d9010701926bad0e31b))

### Chores

- Merge latest parity updates from main ([d35e2b8](https://github.com/ChristopherVR/ooxml/commit/d35e2b809a9942e0f66e78b3c30633d6ba485a2d))
- Merge latest main before parity verification ([0ab8402](https://github.com/ChristopherVR/ooxml/commit/0ab8402cba38fa2cca07746dced32b36e73804f8))

## [1.36.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.36.0) - 2026-10-31

### Features

- **visio:** Build created flowcharts from Visio's hidden CFF masters ([707fb06](https://github.com/ChristopherVR/ooxml/commit/707fb0666d83a92496e36ca2585ba0aa89d5bfbf))
- **visio:** Org chart type change, connection point glue and Belt resize ([b599ecb](https://github.com/ChristopherVR/ooxml/commit/b599ecb24b63a3d2227f9de9734ae6aed93cc120))
- **visio:** Data visualizer connector labels and id-keeping refresh ([f82b7c2](https://github.com/ChristopherVR/ooxml/commit/f82b7c230327ae38a7995b2f02c11f67cb4321d6))
- **visio:** Draw perspective, extrusion, contour and themed bevels ([5c3b3f4](https://github.com/ChristopherVR/ooxml/commit/5c3b3f4d0a6845053204bf724adbfcfa86616ea3))

### Testing

- **visio:** Check tab stop cells against Visio 16 saved XML ([f46c0ad](https://github.com/ChristopherVR/ooxml/commit/f46c0ada069964339b0bcf0d022df7fb0840cc12))

## [1.35.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.35.0) - 2026-10-30

### Features

- **visio:** Flate-compress embedded PDF streams ([e6fa351](https://github.com/ChristopherVR/ooxml/commit/e6fa3512a86d86ecb88768b392996914d8591a17))
- **visio:** Add bevel and 3-D rotation presets with approximate drawing ([875226c](https://github.com/ChristopherVR/ooxml/commit/875226cd1d9e330008ffc9b47f5530ceffca156d))
- **visio:** Follow group members with glued connectors and stencil members ([3aa87c7](https://github.com/ChristopherVR/ooxml/commit/3aa87c70762b331ea0f4cb8440d7a988977d77c0))
- **visio:** Move and resize groups and selections with glue and stencil members ([21cd946](https://github.com/ChristopherVR/ooxml/commit/21cd946aeee137197ba1589a5fcea05f2a81e654))
- **visio:** Edit lanes of charts Visio built, vertical starter, lane membership ([3eaf193](https://github.com/ChristopherVR/ooxml/commit/3eaf193906f20b4ba976382ef556b878b03105eb))
- **visio:** Add Data Visualizer, graphic fields and advanced graphics ([9f19f73](https://github.com/ChristopherVR/ooxml/commit/9f19f73bee4dc22e2940cf21a72b80fec4c60556))
- **visio:** Add control handles, shape actions and tab stops ([2b9f183](https://github.com/ChristopherVR/ooxml/commit/2b9f1831e89ae12844f4082076c13956bf15d321))
- **visio:** Write org charts with Visio's Belt masters and import them ([5872254](https://github.com/ChristopherVR/ooxml/commit/5872254aa72c78930efd3bb143b3823a3facc588))

### Styling

- **visio:** Format the parity ledger and assert unchanged CFF caches ([ec83709](https://github.com/ChristopherVR/ooxml/commit/ec837090b6621b75ade433739ea5785523c08dea))
- **visio:** Drop unused imports and bindings left by the merge ([1df9829](https://github.com/ChristopherVR/ooxml/commit/1df9829e6e94078c911e87089e46b36abe40d567))

## [1.34.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.34.0) - 2026-10-30

### Features

- **visio:** Keep proportions on corner handles and with shift ([9de0a3d](https://github.com/ChristopherVR/ooxml/commit/9de0a3d6e9a7d7deb9fb67e239c74d00db064991))
- **visio:** Draw infinite line geometry across the page ([6785af7](https://github.com/ChristopherVR/ooxml/commit/6785af74715a03087c4f9f9d2fd880253a5401ac))
- **visio:** Apply theme colours separately from Design > Variants > More ([e9e1144](https://github.com/ChristopherVR/ooxml/commit/e9e114426b99ae23d6293872959b53509b1b0d5b))
- **visio:** Add a New-drawing template gallery ([dd7ea20](https://github.com/ChristopherVR/ooxml/commit/dd7ea200977a83f90e9d0f77c1a4812e9346173a))
- **visio:** Open and edit vsdm, vstx, vstm and vssm packages ([53054e9](https://github.com/ChristopherVR/ooxml/commit/53054e9fe3cc465ddbb50a6a40e0026f6a884a55))
- **docx:** Open legacy .doc with tables, headers, notes and formatting ([3ad85e6](https://github.com/ChristopherVR/ooxml/commit/3ad85e653c075e6935e8e2e74d15fa9c59de9181))
- **visio:** Apply theme fonts, effects and connectors separately ([aae09b5](https://github.com/ChristopherVR/ooxml/commit/aae09b5a74a214ddb93ced67ddc8648ea92ac2e5))
- **visio:** Add cross-functional flowchart lanes that stack and resize together ([0fe141b](https://github.com/ChristopherVR/ooxml/commit/0fe141bd0a628d16d5db5c2343656e077049ffb4))
- **docx:** Draw and preserve picture bullets (numPicBullet) ([3206b76](https://github.com/ChristopherVR/ooxml/commit/3206b765bfa8caad2d982ffa498ef680a6271168))
- **docx:** Measure picture bullets and add a Picture bullet command ([e059a2b](https://github.com/ChristopherVR/ooxml/commit/e059a2b0c0235d6a7a5ffad06d57cb43027c8383))
- **docx:** Add find options, wildcards and special codes to Find ([ed81d75](https://github.com/ChristopherVR/ooxml/commit/ed81d7524a6cb5380d098f9d6a9360c07f273cd8))
- **xlsx:** Sort on colour, icon, custom list, case and left to right ([a5fcbc0](https://github.com/ChristopherVR/ooxml/commit/a5fcbc0b20840c08d92f85281800a6fbf014975f))
- **xlsx:** Save table sort, reapply sorts and keep typed sort lists ([e88ee1e](https://github.com/ChristopherVR/ooxml/commit/e88ee1e783a7a8e636c461573077d3203d01cd19))
- **xlsx:** Add View > Split with independently scrolling panes ([b66bbd1](https://github.com/ChristopherVR/ooxml/commit/b66bbd184ff2b95bf007b11147704e73cf632ab8))
- **xlsx:** Save split pane scroll and selections, keep frozen scroll ([bf5bf9d](https://github.com/ChristopherVR/ooxml/commit/bf5bf9d544e03874e2b023076172d7636e71702e))
- **visio:** Resize with Visio's modifiers, locks and edge snapping ([eb4bc59](https://github.com/ChristopherVR/ooxml/commit/eb4bc597aa286d14aaa26d0f745beedf181275c8))
- **xlsx:** Add formula auditing with trace arrows, evaluate and watch ([6648d59](https://github.com/ChristopherVR/ooxml/commit/6648d5910d0a40e2faf92d791611061dc268386e))
- **xlsx:** Trace through names, save ignored errors, add audit rules ([4ffab80](https://github.com/ChristopherVR/ooxml/commit/4ffab80fe0ec464f314b3386b2c21fab712309bd))
- **docx:** Enforce document protection and add Restrict Editing ([b45d6dc](https://github.com/ChristopherVR/ooxml/commit/b45d6dc1ec109ea7bf97c702a406763c9452d3e6))
- **docx:** Dock the Restrict Editing pane and check passwords against Word ([6340399](https://github.com/ChristopherVR/ooxml/commit/63403999b204521d6d255eff14d00c0f49484e06))
- **docx:** Check passwords Word hashed with the legacy key ([8d3d457](https://github.com/ChristopherVR/ooxml/commit/8d3d457ec7c2069b3ac1990eb7a0307b4e56c44e))
- **pptx:** Add custom show editing operations and manage_custom_shows tool ([2dce987](https://github.com/ChristopherVR/ooxml/commit/2dce987baa2feb12c3fd319953153a9d85d76f57))
- **pptx:** Add the Custom Shows dialog and write valid custom show ids ([5e4aca6](https://github.com/ChristopherVR/ooxml/commit/5e4aca69a8ca52e249492cd908dba239104538f3))
- **visio:** Resize nested groups, rotated members and rich selections ([45e5e8c](https://github.com/ChristopherVR/ooxml/commit/45e5e8c26da4b38c5fead77c646ad7a3ff0528cb))
- **visio:** Add org chart position data, Org Chart tab and template thumbnails ([12240ba](https://github.com/ChristopherVR/ooxml/commit/12240baf20246a80c0a6fa432fb12bb47a3b9f2d))
- **visio:** Save data connections and primary keys, refresh by key ([d5d968a](https://github.com/ChristopherVR/ooxml/commit/d5d968ae88bcec5519d2d5b7c49a6f7b45bf831d))
- **visio:** Snap resize to shapes and guides, add Ctrl centre resize and embellishment ([88e5959](https://github.com/ChristopherVR/ooxml/commit/88e5959e90cc89e274a1af65ae7e1a7706a49701))
- **visio:** Add PDF page range, gradients, shadows and embedded fonts ([f4cec01](https://github.com/ChristopherVR/ooxml/commit/f4cec01b5923e37e6b0bbdc9fab66adaa0339da6))
- **visio:** Add picture adjust, crop and container options ([67c93ae](https://github.com/ChristopherVR/ooxml/commit/67c93ae3ea5737cb51691575fe9b2088d3fee105))
- **visio:** Write cross-functional flowcharts in Visio's list structure ([155a625](https://github.com/ChristopherVR/ooxml/commit/155a6259e770f3952ef37c84ca0f940ace632aba))

### Bug Fixes

- **visio:** Bound signature removal and refuse signatures it cannot remove ([2026867](https://github.com/ChristopherVR/ooxml/commit/20268676af0303d34f409628b35c1901f1168763))
- **docx:** Say why a legacy .doc picture without data is left out ([5d25d8d](https://github.com/ChristopherVR/ooxml/commit/5d25d8d4b80055118348ca058a7ebd729d86f611))
- **docx:** Keep saving a legacy .doc as .doc and add saveDocx ([2e91700](https://github.com/ChristopherVR/ooxml/commit/2e91700191d72b0116def67da6a328b7344b99f8))
- **visio:** Edit connectors Visio glued to PinY with native evidence ([9072369](https://github.com/ChristopherVR/ooxml/commit/907236938f9fc37d23ae3427f2848354833cc0b4))
- **visio:** Keep corner handles proportional and scale selections from the centre ([8df7e8e](https://github.com/ChristopherVR/ooxml/commit/8df7e8ea470e84858ab0ab62e93e250ed1e82cb6))
- **xlsx:** Refresh public surface and type visio resize tests ([8b662f7](https://github.com/ChristopherVR/ooxml/commit/8b662f7ad87aed9763c17b85fb9b25a9aba3f584))
- **docx:** Refresh the root entry public surface snapshot ([d7f9b72](https://github.com/ChristopherVR/ooxml/commit/d7f9b729ef889e32b956f7b8f319ee56f401d9f0))
- **visio:** Accept container and picture edits from the viewer ([fb1bb20](https://github.com/ChristopherVR/ooxml/commit/fb1bb206acb8841f72dd0a9bf9bbcb8c84c30936))

### Build & CI

- **deps:** Pin @christophervr/ole2 0.14.0 for the legacy .doc model ([4bc6209](https://github.com/ChristopherVR/ooxml/commit/4bc62092edec777c2785a17bd7319d105169f412))

### Styling

- Format picture bullet numbering and the custom shows template ([2cdcec1](https://github.com/ChristopherVR/ooxml/commit/2cdcec1c9e79ced33688aa18573002ce77034b0d))

## [1.33.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.33.0) - 2026-10-30

### Features

- **diagram:** Preserve node pictures through layout reflow ([95beac5](https://github.com/ChristopherVR/ooxml/commit/95beac591882524670aaa2fa0ace9e65dabcf670))
- **pptx:** Retain smartart pictures across native reflow and save ([a91af54](https://github.com/ChristopherVR/ooxml/commit/a91af54e9bc20561df0e55f5b23f2f0f28836e6e))
- **drawingml:** Share rich picture effects and tiled fills ([3df41df](https://github.com/ChristopherVR/ooxml/commit/3df41df34f80c851ce45044cd01edd9c1afdf238))
- **chart:** Share cached region map geometry and rendering ([53531e8](https://github.com/ChristopherVR/ooxml/commit/53531e817fbef4ebe1e013ff95e048828949882d))
- **visio:** Admit and edit embedded extended charts ([8bb71c7](https://github.com/ChristopherVR/ooxml/commit/8bb71c7be4dfaa23c14fc625bb74b1ea057cd6de))
- **chart:** Expose localized map approximation captions ([b003c75](https://github.com/ChristopherVR/ooxml/commit/b003c7549cbdfa6f9a456c9553a699824d6ae4ed))
- **xlsx:** Keep phonetic guides of shared strings ([0eb17c8](https://github.com/ChristopherVR/ooxml/commit/0eb17c8f27f1e0e7067ddc5fa88b46dc46dc2d2e))
- **xlsx:** Split text to columns at fixed-width break positions ([d7fdac5](https://github.com/ChristopherVR/ooxml/commit/d7fdac5f9c0dc6be227e2faaa2fdc648048cafa6))
- **chart:** Draw 3-D charts in the core painter ([a31f208](https://github.com/ChristopherVR/ooxml/commit/a31f20802bff07e945ca76495de22b57609c7d39))
- **visio:** Recalculate through dynamic and unknown formula dependencies ([c3134ec](https://github.com/ChristopherVR/ooxml/commit/c3134ecbaabe112387eb9db92f599d22aa8ab3b0))
- **visio:** Keep container membership in Visio form and maintain it on edits ([db4d741](https://github.com/ChristopherVR/ooxml/commit/db4d741c3046ad397d16071e9cc4bd24f7e94403))
- **xlsx:** AutoFilter drop-down with custom, top 10, dynamic and colour criteria ([27cba8b](https://github.com/ChristopherVR/ooxml/commit/27cba8b2a7e7f39638eb0a52cf162cf25672691e))

### Bug Fixes

- **xlsx:** List the current gaps in the Feature Status dialog ([f00da37](https://github.com/ChristopherVR/ooxml/commit/f00da37289ffc4130ac18ee23503f5ea2302774f))
- **docx:** Describe formatting revision recording correctly ([a4ba9eb](https://github.com/ChristopherVR/ooxml/commit/a4ba9eb9956ab3c003451e2f6d0b8d18c8fdba7b))
- **chart:** Match native funnel bar spacing ([cdaacaa](https://github.com/ChristopherVR/ooxml/commit/cdaacaa9e810619163ece773f164b2d2d98eb1a2))
- **chart:** Align map paint and sparse values with native source ([5a5aaf9](https://github.com/ChristopherVR/ooxml/commit/5a5aaf9252243bebe006d5ea968630511fab4013))
- **diagram:** Preserve picture layout roles colors and frame extent ([f31dbb9](https://github.com/ChristopherVR/ooxml/commit/f31dbb9096793368d090f46f5fe00f222785b89d))
- **chart:** Honor native map labels and formatting defaults ([b5e8607](https://github.com/ChristopherVR/ooxml/commit/b5e8607cd0fed412d15df0124611edf057751f11))
- **chart:** Bound cached geography allocation across rings ([b393fb3](https://github.com/ChristopherVR/ooxml/commit/b393fb32da7f0f444edb13eb79bfd04d3b7a730a))
- **diagram:** Bind native picture fills to presentation roles ([f1ebce2](https://github.com/ChristopherVR/ooxml/commit/f1ebce269c8f98258ff8b28c26e19c501ebb020e))
- **visio:** Hydrate uncached embedded chart sources ([bb2ff8d](https://github.com/ChristopherVR/ooxml/commit/bb2ff8d1e6ed881771b6a399267b3f0cb9dbb2a0))
- **drawingml:** Match native picture effect semantics ([335f911](https://github.com/ChristopherVR/ooxml/commit/335f9113a26ae7f2836314cfd41bf78430e331bd))
- **diagram:** Keep authored node styling above role colors ([1ce1b6b](https://github.com/ChristopherVR/ooxml/commit/1ce1b6b2a98334de8d6e0a33b5a7375e9981a939))
- **pptx:** Preserve compact map source index contracts ([4fbf5a0](https://github.com/ChristopherVR/ooxml/commit/4fbf5a0832418fb97dc9e130287eeb93958207b1))
- **chart:** Parse schema-defined map color breakpoints ([c7e84f1](https://github.com/ChristopherVR/ooxml/commit/c7e84f124d234dc5bb42010371db20f205c5976a))
- **visio:** Target the displayed extended chart part ([fd34b31](https://github.com/ChristopherVR/ooxml/commit/fd34b31c59755fc245e9a8f1a6aa2fdd55f4f9eb))
- **chart:** Retain explicit legacy color positions with counts ([9260eeb](https://github.com/ChristopherVR/ooxml/commit/9260eeb1a692966b13aad37b9b79042d8c067da5))
- **pptx:** Keep SmartArt shapes and exact region-map dimensions after rebase ([7626781](https://github.com/ChristopherVR/ooxml/commit/762678164540d5a35d34cd57261f508d0972a8aa))
- **xlsx:** Write fullCalcOnLoad only when cached results may be stale ([2fc799a](https://github.com/ChristopherVR/ooxml/commit/2fc799a2a658c77e5e573178c2f186c4aa617564))
- **xlsx:** Drop unused filter imports ([14ccbbd](https://github.com/ChristopherVR/ooxml/commit/14ccbbd0b69f7dc7c72ca268d42bb136d2c4c06a))
- **xlsx:** Refresh the public surface snapshot and menu typing ([ca2cd5d](https://github.com/ChristopherVR/ooxml/commit/ca2cd5d1b812233a738bf9d76dc00082e244d45a))
- **pptx:** Keep SmartArt shapes, pictures and captions through text pane edits ([9cc6fbf](https://github.com/ChristopherVR/ooxml/commit/9cc6fbfa07785555bf8e8e67ee5d895404c2c730))

### Refactor

- **drawingml:** Share validated raster image dimensions ([4fb3c00](https://github.com/ChristopherVR/ooxml/commit/4fb3c0083faa121bf88615ebf39948f27d2848d7))

### Testing

- **xlsx:** Give the defined-name work limit checks a runner-safe budget ([26453c6](https://github.com/ChristopherVR/ooxml/commit/26453c645a72be6013a6414566aef11914952439))
- **drawingml:** Extend native picture effect controls ([6e3ef0d](https://github.com/ChristopherVR/ooxml/commit/6e3ef0d06099704166ba0803d3efced5af519771))
- **ui:** Compare shared renderers with native office captures ([8bf9556](https://github.com/ChristopherVR/ooxml/commit/8bf955623369ed0de740d1a746a250489fb49bf6))
- **chart:** Assert native extended title defaults and overrides ([7f878c8](https://github.com/ChristopherVR/ooxml/commit/7f878c8a45758380264d766302803344284bade7))
- **ui:** Bind visual measurements to captured source hashes ([fa28a07](https://github.com/ChristopherVR/ooxml/commit/fa28a070063fe93843b7f2c0299aa83225315258))
- **xlsx:** Give the allocation guard timings a runner-safe budget ([b10907c](https://github.com/ChristopherVR/ooxml/commit/b10907cdea6604629146188831c0c6d43fc0035a))

## [1.32.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.32.1) - 2026-10-29

### Bug Fixes

- **xlsx:** Escape every interpolated SVG attribute in shape and control views ([cf18fff](https://github.com/ChristopherVR/ooxml/commit/cf18fff438a6a71d2180dacbabc44f07c3c9312d))

### Testing

- **xlsx:** Keep the lexeme equivalence sweeps inside the timeout ([3a4d48a](https://github.com/ChristopherVR/ooxml/commit/3a4d48a7018e4b3aef8d695e0369f1cd9c4f971a))

## [1.32.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.32.0) - 2026-10-29

### Features

- **teams:** One status per person across tabs, and busy during meetings ([#233](https://github.com/ChristopherVR/ooxml/issues/233)) ([119432c](https://github.com/ChristopherVR/ooxml/commit/119432c9bfb11e079e0372ff0f4e95d8ebfbbb6f))
- **pptx:** Accept effects, line options and path gradients on shapes ([#230](https://github.com/ChristopherVR/ooxml/issues/230)) ([a22501f](https://github.com/ChristopherVR/ooxml/commit/a22501fb6044c526f1860b1fae12eb49d6e43ce7))
- **xlsx:** Start seasonal FORECAST.ETS from Excel's exact chain rule ([af3c103](https://github.com/ChristopherVR/ooxml/commit/af3c1038cd3f5d76adfc70e64dd5a8e97b09eb9a))
- **xlsx:** Approximate the ETS start for 4 seasons plus a partial one ([606893a](https://github.com/ChristopherVR/ooxml/commit/606893aa768eb8ea16c6a08876a71b9cc55700f8))
- **xlsx:** Search Excel's ETS (alpha, beta) lattice and its report map ([31fb89e](https://github.com/ChristopherVR/ooxml/commit/31fb89e2de3b63d17d26460a038db15428f13405))
- **xlsx:** Search Excel's seasonal ETS triples where the start is exact ([598b846](https://github.com/ChristopherVR/ooxml/commit/598b8468e6a005bd0298fe7ed32ab1b2fb59d877))
- **xlsx:** Fit the 1/6 ETS family with its own pair (0.166667, 0.0833333) ([1987910](https://github.com/ChristopherVR/ooxml/commit/1987910c34011e568644d2261e76bd449a8a027b))
- **xlsx:** Replace the ETS stand-in pairs with Excel's own lattice ([b1ccdf9](https://github.com/ChristopherVR/ooxml/commit/b1ccdf98b4948b24caf7278392d66546f4dd2402))
- **xlsx:** Start seasonal FORECAST.ETS exactly for 3 seasons and 2 ([6dd12a2](https://github.com/ChristopherVR/ooxml/commit/6dd12a209cb1cf6f6b2f164bc16ab285f68d8c43))
- **xlsx:** Extend the exact 3-season ETS start to ceil(m / 2) + 1 points ([6e1d84f](https://github.com/ChristopherVR/ooxml/commit/6e1d84f300a185a888ec091eaab030535230f219))
- **xlsx:** Search seasonal ETS parameters on the padded series ([6c012c5](https://github.com/ChristopherVR/ooxml/commit/6c012c56fbcfbd12610bbb10160c9d84e5cf6a7b))
- **xlsx:** Start FORECAST.ETS exactly for 4m+r and 3m+ points ([1093514](https://github.com/ChristopherVR/ooxml/commit/10935140610ce8aadc00dcac03e3342c5e718da7))
- **xlsx:** Start FORECAST.ETS exactly for 2 seasons plus a partial one ([1b17e17](https://github.com/ChristopherVR/ooxml/commit/1b17e17e6651650cc39c135d82faf5ddfd443d02))
- **xlsx:** Start FORECAST.ETS exactly below 2 seasons ([3e841eb](https://github.com/ChristopherVR/ooxml/commit/3e841ebc9ec4d13587b26251460410291344cdc9))

### Bug Fixes

- **xlsx:** Detect seasonality by autocorrelation like Excel ([7208f82](https://github.com/ChristopherVR/ooxml/commit/7208f8225faca5afcea90cc76dcc7086a6856495))
- **xlsx:** Match Excel's 6-point ETS start and record its start states ([c3314ee](https://github.com/ChristopherVR/ooxml/commit/c3314eef49223c6e08da7b06105a241e3cb151ec))
- **xlsx:** Search FORECAST.ETS smoothing like Excel, swap MEDIAN, MIN ([aa16418](https://github.com/ChristopherVR/ooxml/commit/aa1641847cda58891fa62f45692bd949634fedc3))
- **xlsx:** Choose FORECAST.ETS parameters on the hold-out cost ([407c87c](https://github.com/ChristopherVR/ooxml/commit/407c87c262329d848167c342fc0d5b048edad2a4))
- **xlsx:** Match Excel's FORECAST.ETS start trend for 4 and 5 values ([6f6be1f](https://github.com/ChristopherVR/ooxml/commit/6f6be1f120935199c077d2ffa94603176de5f547))
- **xlsx:** Resolve code scanning alerts in escaping and workflow pins ([52c1c28](https://github.com/ChristopherVR/ooxml/commit/52c1c2815f4aa74ceb84414987913f8c0aa7fe7b))
- **pptx:** Edit tag and customer-data owners without regrouping slides ([adbe9ca](https://github.com/ChristopherVR/ooxml/commit/adbe9ca129f0c4fcb18dd850bfd486091c569813))
- **geometry:** Draw arc, pie, chord and blockArc sweeps that wrap past 0 ([ee4a502](https://github.com/ChristopherVR/ooxml/commit/ee4a502022d615bfee5057bed4d87804265e90e2))

### Documentation

- **xlsx:** Record ETS start-state hypotheses ruled out against Excel ([e73fea8](https://github.com/ChristopherVR/ooxml/commit/e73fea8ea15197cde26c978b1e6e964995486000))
- **xlsx:** Record ETS cost variants that lose to the hold-out cost ([1d8d0c8](https://github.com/ChristopherVR/ooxml/commit/1d8d0c8536de716efe623bf8edba8d2f31aff4be))
- **xlsx:** Record what the seasonal ETS start does not depend on ([f7602e8](https://github.com/ChristopherVR/ooxml/commit/f7602e8f16e436ad65393f2597ca390b49ab2398))
- **xlsx:** Record that the lowest seasonal ETS cost does not pick Excel's period ([5847116](https://github.com/ChristopherVR/ooxml/commit/58471162e30b202355e77417e2d2f802e88ce716))
- **xlsx:** Record Fisher, ADF and KPSS negatives for the ETS rules ([9ddccc5](https://github.com/ChristopherVR/ooxml/commit/9ddccc5e470d99337a5d08a1f3008a6fcbd8650a))

### Testing

- **xlsx:** Record Excel's FORECAST.ETS starting-state maps and laws ([c1c5bff](https://github.com/ChristopherVR/ooxml/commit/c1c5bff5a4ecd5176b16f09e41513390add42973))
- **xlsx:** Re-measure the ETS tolerances on the hold-out search ([120726c](https://github.com/ChristopherVR/ooxml/commit/120726c959d5f20ac355aa4799714f226a622043))
- **xlsx:** Commit the ets-init9 to ets-init12 series fixtures ([6b3251d](https://github.com/ChristopherVR/ooxml/commit/6b3251de5403705006a4c4cb0c2de0a452f7384c))
- **xlsx:** Record seasonality detection and drift probes from Excel ([47b8101](https://github.com/ChristopherVR/ooxml/commit/47b8101f1537e2b74f23ddbb1664bd664071f563))
- **xlsx:** Record seasonality amplitude sweep and rule out ETS hypotheses ([18d685b](https://github.com/ChristopherVR/ooxml/commit/18d685b15923b23e5958655462be83e7fdab2f82))
- **xlsx:** Check the short-season rules on seasons 14, 16 and up to 40 ([ae973c0](https://github.com/ChristopherVR/ooxml/commit/ae973c0d7767f891aa9de88c4f505f208b71ca91))

## [1.31.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.31.0) - 2026-10-29

### Features

- **xlsx:** Add the forecast.ets functions ([2272c4d](https://github.com/ChristopherVR/ooxml/commit/2272c4db6e77db512840250eb238614a2db7567b))
- **teams:** Stamp and migrate the workspace schema version ([a536adc](https://github.com/ChristopherVR/ooxml/commit/a536adc55f2212d4b47b2aac1ca9799acdf94643))
- **teams:** Validate message authorship in updates ([9ab23ec](https://github.com/ChristopherVR/ooxml/commit/9ab23ec2096dceb15b348ea7c90270e7911b7d58))
- **visio:** Evaluate the remaining shapesheet functions ([1940c7b](https://github.com/ChristopherVR/ooxml/commit/1940c7b557416bd9715b25942fc889462b313901))
- **visio:** Recalculate dependent cells after text edits ([08bb874](https://github.com/ChristopherVR/ooxml/commit/08bb874e479fe11049bd8ad17b3634d3c8fbccf6))
- **docx:** Stamp the last-modified time when a host asks on save ([8fd056a](https://github.com/ChristopherVR/ooxml/commit/8fd056a79271bb55195cd0f500da876e59a83393))
- **docx:** Update the bound custom xml when a bound control is edited ([ab14bf4](https://github.com/ChristopherVR/ooxml/commit/ab14bf4c53b3db1ec277612d6911f3a22f9466c9))
- **docx:** Save edits to the formatting of existing paragraph styles ([4716ef0](https://github.com/ChristopherVR/ooxml/commit/4716ef0dcbcdb50b47b3823b703a7231630538e4))
- **teams:** Validate channel, tab and pin ownership in updates ([684fb3b](https://github.com/ChristopherVR/ooxml/commit/684fb3b9b06b94c61d8752d81f64023d69e305e9))
- **teams:** Send credentials in the websocket subprotocol ([2f4572e](https://github.com/ChristopherVR/ooxml/commit/2f4572ec67adb78e71a434c17ff3a4c9f314b76a))
- **xlsx:** Compare forecast.ets with excel and calibrate it ([adccf86](https://github.com/ChristopherVR/ooxml/commit/adccf863749d18a14b634ec3d75e60231a3f2893))
- **xlsx:** Add forecast sheet ([cacb63e](https://github.com/ChristopherVR/ooxml/commit/cacb63e5e7ba8e3e42ecd2af5045a636eedfd41b))
- **visio:** Follow literal INDIRECT addresses in the dependency graph ([17bcdca](https://github.com/ChristopherVR/ooxml/commit/17bcdca3f444552a785da0c1ceda1bef22c5b819))
- **visio:** Scope edit admission to the formulas an edit reaches ([6b7e82c](https://github.com/ChristopherVR/ooxml/commit/6b7e82c300bc1c0a3441ffd1813082dc75652e74))
- **visio:** Freeze cells that read a deleted shape like Visio does ([d7f1241](https://github.com/ChristopherVR/ooxml/commit/d7f1241391dd640836c798f197265ffba0ecf94c))
- **docx:** Add Word reference corpus with layout comparison and reopen check ([899cce1](https://github.com/ChristopherVR/ooxml/commit/899cce197c6ae71fa0308e8d21a863d2607d85c1))
- **teams:** Validate meetings, roster, chat members and content size ([05565a0](https://github.com/ChristopherVR/ooxml/commit/05565a0dc83c0a292fa20202fa1be1b54623b7d4))
- **teams:** Offer moderation in the app and back off on refusals ([0801ef2](https://github.com/ChristopherVR/ooxml/commit/0801ef2f68dc98e0b30a04687708b6bfdd5bf549))
- **teams:** Scope files, compact rooms and add metrics to the server ([9c2f821](https://github.com/ChristopherVR/ooxml/commit/9c2f821d160f158176b426b9a5a2c7bf3212c083))
- **visio:** Duplicate glued lines and move master instances ([cf827b2](https://github.com/ChristopherVR/ooxml/commit/cf827b200420b4ab7d1825544e14758da6844541))
- **docx:** Edit rows, columns and cells of merged and nested tables ([a28e61c](https://github.com/ChristopherVR/ooxml/commit/a28e61cb8a31087fe22ec411ef5cf620e09528f8))
- **xlsx:** Draw worksheet shapes and form controls ([656762d](https://github.com/ChristopherVR/ooxml/commit/656762d445d8516c5415ceaa0a6036e194d603f5))
- **xlsx:** Show header pictures, offsets and theme colours in print ([47fb4bd](https://github.com/ChristopherVR/ooxml/commit/47fb4bdef22f45959d68473248b31ed779a92d6b))
- **xlsx:** Add scenario summary and merge ([58d9b07](https://github.com/ChristopherVR/ooxml/commit/58d9b074d052a1f2a82e36ca700b785057ba48a7))
- **xlsx:** Add custom views ([671a7a9](https://github.com/ChristopherVR/ooxml/commit/671a7a965bc1bf5d877b0f89a2f3679c2ca86a69))
- **xlsx:** Group and ungroup sparklines ([4bbd9f8](https://github.com/ChristopherVR/ooxml/commit/4bbd9f8ca19b9570fc8ff11b0347164526f46926))
- **xlsx:** Share notes, rules, links, tables and charts in collab ([6a4daa5](https://github.com/ChristopherVR/ooxml/commit/6a4daa531f065a3f1af766bf99d6307733bde4ec))
- **xlsx:** Copy multi-area selections and lift the paste tile cap ([d60224f](https://github.com/ChristopherVR/ooxml/commit/d60224f1684f8af78848ca6372b29c05f6c6830d))
- **xlsx:** Paste into multi-area selections and refuse multi-area cut ([15061b1](https://github.com/ChristopherVR/ooxml/commit/15061b1dec4903a861fc1ef700247d3fda9ae50b))

### Bug Fixes

- **xlsx:** Shift data tables on row and column edits ([1aad48c](https://github.com/ChristopherVR/ooxml/commit/1aad48c9e05955db0111aaf67e3d0ddb12fa7c1b))
- **docx:** Keep unmodelled run properties through run edits ([f85075a](https://github.com/ChristopherVR/ooxml/commit/f85075a5acb15c04eef3e33ee97bd4c7d02f119c))
- **docx:** Keep the vml fallback when a shape is edited ([ce214cc](https://github.com/ChristopherVR/ooxml/commit/ce214cca7689cafda2a95c7586b4ae48fb0d0f3e))
- **xlsx:** Shift scenarios on row and column edits ([63b6b84](https://github.com/ChristopherVR/ooxml/commit/63b6b845c4977fa4b4cc490441c38d1f5e5cf00f))
- **xlsx:** Keep defined name attributes and all workbook windows on save ([93b2606](https://github.com/ChristopherVR/ooxml/commit/93b26067f1bbf5c1a74ed3c4dcc253aaad402d56))
- **docx:** Align vertically merged cell text across the whole merge ([7b524bc](https://github.com/ChristopherVR/ooxml/commit/7b524bcc28012f403ab651ca91aad426b8b02854))
- **docx:** Register the merge and split ribbon action ids ([a5d10d4](https://github.com/ChristopherVR/ooxml/commit/a5d10d45f2b03d1ba6112e2acf0c95efcaa237bc))
- **docx:** Match Word on paragraph spacing, justify squeeze and float sides ([58e277c](https://github.com/ChristopherVR/ooxml/commit/58e277ce451207a11ddead8bd5b64dba9a23bfcc))
- **docx:** Follow Word's measured paragraph spacing rules ([bd93d94](https://github.com/ChristopherVR/ooxml/commit/bd93d942496537cebe715f1d2c57a81077dda90b))
- **xlsx:** Make collab object lists race-free with top-level maps ([9530694](https://github.com/ChristopherVR/ooxml/commit/95306945b24407f18dffd652d341089a47ca5316))
- **docx:** Match Word equation heights and list indents, record caret x ([5e51378](https://github.com/ChristopherVR/ooxml/commit/5e51378d484b6f8538d29b7878f260ec8e97f233))
- **docx:** Size merged table rows and spaces like Word ([853787f](https://github.com/ChristopherVR/ooxml/commit/853787f8c59c6be78313ba1c8caf464f1d13501d))
- **xlsx:** Reproduce Excel's FORECAST.ETS model, stats and interval ([c7865a2](https://github.com/ChristopherVR/ooxml/commit/c7865a2df1317bc05545aad80e60cdcbe9427747))

### Refactor

- **visio:** Split the formula evaluator into cohesive modules ([66e2b4f](https://github.com/ChristopherVR/ooxml/commit/66e2b4ffa7ccd0975985312082bcf6e92df9c2ee))

### Documentation

- **xlsx:** Generate the supported function list ([efe4c1c](https://github.com/ChristopherVR/ooxml/commit/efe4c1c5eeccf84c89f4668b279928f8555cf3c8))
- **visio:** Graduate formatting, duplication and geometry editing ([113d51b](https://github.com/ChristopherVR/ooxml/commit/113d51b7b8ce1bddc5c315f638cb96626f9f9382))

### Testing

- **automation:** Snapshot mcp tool names and schemas ([6469eac](https://github.com/ChristopherVR/ooxml/commit/6469eace8bbcdb604c5d9681fccd59e6bc6e68a3))
- **docx:** Snapshot the public export surface ([f025c62](https://github.com/ChristopherVR/ooxml/commit/f025c6242e9ae502ffac90accc1ef1e8c980ae92))
- **chart:** Name the accepted native gradient raster gaps ([4b21b72](https://github.com/ChristopherVR/ooxml/commit/4b21b727d63cb6f29c7005cad1e270be388dc128))
- **chart:** Record native two-stop alpha weighting evidence ([2b0cb3a](https://github.com/ChristopherVR/ooxml/commit/2b0cb3a659c534c50a51e843d7da889edbc34bdd))
- **automation:** Keep the pptx schema snapshot out of the formatter ([21bac92](https://github.com/ChristopherVR/ooxml/commit/21bac92f9bb8d54b220d8240f53505a7000fed12))
- **visio:** Record native master-instance and glue edit cases ([68b03bd](https://github.com/ChristopherVR/ooxml/commit/68b03bd06430af0bac637f98b6b7ec791f8a3da0))
- **docx:** Fix the table structure Word reopen check ([a21b0ea](https://github.com/ChristopherVR/ooxml/commit/a21b0ea3300eff5cde102dee7a8637bb319bfbdb))
- **docx:** Compare paragraph and float positions with the Word corpus ([a4d38e6](https://github.com/ChristopherVR/ooxml/commit/a4d38e623be44a25bff911c83fc9d5e094b8eaf6))
- **docx:** Pin paragraph spacing to a Word probe fixture ([fa73e6f](https://github.com/ChristopherVR/ooxml/commit/fa73e6f9867991657121dbce4062d521f1129b0a))
- **xlsx:** Strip the part maps in the old-room collab test ([2c19790](https://github.com/ChristopherVR/ooxml/commit/2c19790ada6dd3e261dddda126e04c685a503906))
- **chart:** Record translucent gradients over opaque backdrops ([7afd300](https://github.com/ChristopherVR/ooxml/commit/7afd300d057fea24b019efca945e83bf9b06d6a5))

### Styling

- Format files from the stability work ([6ebb965](https://github.com/ChristopherVR/ooxml/commit/6ebb965ec54f2424db7297ff89a1fda5066ea280))
- Drop unused visio imports and format merged files ([41d4e2a](https://github.com/ChristopherVR/ooxml/commit/41d4e2a2bbd5b84e9c3a66e66dc6923772b93bbc))

## [1.30.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.30.1) - 2026-10-28

### Bug Fixes

- **pptx:** Stretch textPlain WordArt to fill its shape ([#226](https://github.com/ChristopherVR/ooxml/issues/226)) ([120d3ce](https://github.com/ChristopherVR/ooxml/commit/120d3ce4e4e4dd8c5830902230fabb5e2c8dcfe7))
- **pptx:** Keep the timed advance of a slide with no transition ([df75415](https://github.com/ChristopherVR/ooxml/commit/df75415df55557f9366732550540a149821ab939))

## [1.30.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.30.0) - 2026-10-28

### Features

- **text:** Share font selection with word script layout ([59ad0a2](https://github.com/ChristopherVR/ooxml/commit/59ad0a2e8249d3ffc9be34c2c9e6f9ffe8b3b07a))
- **chart:** Share manual plot layout across chart painters ([18b79c0](https://github.com/ChristopherVR/ooxml/commit/18b79c04bb1d2aa914630453413d995d0bb54922))
- **chart:** Share smooth series paths and authored strokes ([7329e5c](https://github.com/ChristopherVR/ooxml/commit/7329e5cbb546a041c0e67417fbe84e9d3dc415a2))
- **chart:** Share point label offsets and pie leader lines ([861f78f](https://github.com/ChristopherVR/ooxml/commit/861f78f5d9ba0fa93ed6e85ddfc209fd2bf828ca))
- **drawingml:** Render guide-driven custom shapes in word ([81558e6](https://github.com/ChristopherVR/ooxml/commit/81558e6fcfdb2a64ced22661410cbdfba954cea2))
- **drawingml:** Share picture crop with excel ([f093c0f](https://github.com/ChristopherVR/ooxml/commit/f093c0f6d1c2ea96736613990e870143d770774e))
- **chart:** Share calendar date axis rendering ([474de5c](https://github.com/ChristopherVR/ooxml/commit/474de5c4f2418ee7b67ec34a5e08c8eefa4bb992))
- **chart:** Share chart data table layout and rendering ([09fbdf1](https://github.com/ChristopherVR/ooxml/commit/09fbdf1ec8016b376b67053d8a5575fc3d1ef145))
- **drawingml:** Share ordered picture effects with excel ([b669575](https://github.com/ChristopherVR/ooxml/commit/b669575a041ab25169a7c83757075fe9dffe390a))
- **chart:** Share funnel geometry and neutral rendering ([28f6ce3](https://github.com/ChristopherVR/ooxml/commit/28f6ce302fa5791a11819209d6501e97e971b80b))
- **chart:** Share box distributions and neutral rendering ([6390e30](https://github.com/ChristopherVR/ooxml/commit/6390e30ac6994e6891f8324e4264949f66e0a0a0))
- **diagram:** Paint cached pictures in word and excel ([f254d51](https://github.com/ChristopherVR/ooxml/commit/f254d51eeed81279dd9f971cb7ac496364738ec2))
- **drawingml:** Share source-backed text body 3d codecs ([bcf2a0a](https://github.com/ChristopherVR/ooxml/commit/bcf2a0a491c6e4dc4e5fd4f5b615f3673285cadf))
- **visio:** Improve selection dragging and resizing ([60cf8dd](https://github.com/ChristopherVR/ooxml/commit/60cf8dd9c547f16e114b98ae01fed0968aca5866))
- **visio:** Support anchored resizing of flat local groups ([d95c129](https://github.com/ChristopherVR/ooxml/commit/d95c1295e1f7b848579426d338d2f9740400ac99))

### Bug Fixes

- **pptx:** Autocorrect only the text typed in this edit ([0e5a85e](https://github.com/ChristopherVR/ooxml/commit/0e5a85e496e0d53e36c00e6fdfd5dd3749337d8a))
- **pptx:** Keep browser-local blob URLs out of the collaboration room ([433891b](https://github.com/ChristopherVR/ooxml/commit/433891b1db9a173780e6ad59cad56d92a5a0e929))
- **chart:** Resolve chartex axes by position to avoid prototype pollution ([16edc2f](https://github.com/ChristopherVR/ooxml/commit/16edc2fd96b261ecbfbe388491fe12494be15b89))
- **drawingml:** Separate guide and path coordinate spaces ([4db9fe1](https://github.com/ChristopherVR/ooxml/commit/4db9fe140ec43aae8cac6cae8846ccf4dad9ba58))
- **chart:** Export shared date format tokenizer ([b928657](https://github.com/ChristopherVR/ooxml/commit/b928657532d41bec6a83a5969c03be922ef0a90a))
- **drawingml:** Bound picture luminance and report extensions ([a36e847](https://github.com/ChristopherVR/ooxml/commit/a36e84725c483815ae7508872dd4d89c5a8375b2))
- **chart:** Paint date ticks over plot backgrounds ([e3fad37](https://github.com/ChristopherVR/ooxml/commit/e3fad379f6d990c1ad85658e751cb84176ca7852))
- **docx:** Load media for cached smartart pictures ([149b350](https://github.com/ChristopherVR/ooxml/commit/149b35025750b5189813e34cfa33cd1ff5757a17))
- **chart:** Retain table names and exclude hidden box series ([292dc25](https://github.com/ChristopherVR/ooxml/commit/292dc25c22544d9179d5c0fd31327a3d0aafb462))
- **chart:** Match native funnel label and box mean defaults ([06bbf26](https://github.com/ChristopherVR/ooxml/commit/06bbf26e496f00270eca67472087454496217cc1))
- **drawingml:** Preserve anchors and guard text 3d edits ([617a029](https://github.com/ChristopherVR/ooxml/commit/617a02979d5cdae5e3818afd8fb79af367de25eb))
- **drawingml:** Preserve omitted picture source formatting ([5e2d57d](https://github.com/ChristopherVR/ooxml/commit/5e2d57dfe0b3076be7c6cb5b086c596643eb5203))

### Refactor

- **opc:** Share hyperlink policy with explicit host protocols ([5f8ac72](https://github.com/ChristopherVR/ooxml/commit/5f8ac72edbe4fff4d2fa303ed3ce8a471762bd12))

### Documentation

- Record further shared office capability delivery ([845ee99](https://github.com/ChristopherVR/ooxml/commit/845ee99bdc290e148c485c87e64d853a5884e7f8))

### Testing

- **text:** Verify script layout in every word binding ([db1493b](https://github.com/ChristopherVR/ooxml/commit/db1493b4ee95a3613e9d19fd05de213bb844d650))
- **diagram:** Guard optional word media in picture assertion ([c8f5d14](https://github.com/ChristopherVR/ooxml/commit/c8f5d14ddcdef1ee04de6d4f3e557d1719eae5e8))
- **drawingml:** Verify shared pictures and custom shapes in hosts ([226a395](https://github.com/ChristopherVR/ooxml/commit/226a3950257133de1d7208ea31702bd8260ab620))

### Chores

- Integrate main before shared capability push ([9dc78da](https://github.com/ChristopherVR/ooxml/commit/9dc78da5262a854807b9fc8395f1fd97f71c2eb4))

## [1.29.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.29.0) - 2026-10-28

### Features

- **pptx:** Save chart labels and series colours through core ([4b25d98](https://github.com/ChristopherVR/ooxml/commit/4b25d98dc70d336d400e185d2af60b190889c4fe))
- **chart:** Share rich title and axis save semantics ([d55e49d](https://github.com/ChristopherVR/ooxml/commit/d55e49da53b2beef0e8215d76376b42bb74e16cd))
- **drawingml:** Share outlines effects and theme style matrices ([1bcb6c2](https://github.com/ChristopherVR/ooxml/commit/1bcb6c228370994984ecc277f2d456705fae1134))
- **drawingml:** Preserve and author pattern and picture fills ([b30778e](https://github.com/ChristopherVR/ooxml/commit/b30778e085f626605c3c42edd1e966733dc77d78))
- **diagram:** Share interpreted SmartArt previews across products ([f9dd019](https://github.com/ChristopherVR/ooxml/commit/f9dd0197da1871da3178a2d3ee880fe27266f0c0))
- **chart:** Add safe hierarchical ChartEx editing primitives ([1759131](https://github.com/ChristopherVR/ooxml/commit/17591312e4b41bdf6a10873f54d43bea979cfcc6))
- **chart:** Bind ChartEx edits to Word and Excel storage ([8443244](https://github.com/ChristopherVR/ooxml/commit/8443244f5520e967b5ddda797b27ddf5929b7eb7))
- **chart:** Preserve hidden labels and edit cell label ranges ([b17afec](https://github.com/ChristopherVR/ooxml/commit/b17afecadcfc83aa94431d3cf89e8e7621c67ec2))
- **chart:** Add shared advanced formatting intents ([c4d6fa1](https://github.com/ChristopherVR/ooxml/commit/c4d6fa115445ef6bc99b341c92a46941a326859a))
- **chart:** Allocate fresh embedded workbook data sheets ([909bc58](https://github.com/ChristopherVR/ooxml/commit/909bc582f793e08b63671d82abe70440a49afdfd))
- **diagram:** Share SmartArt style and color authoring ([86b43a4](https://github.com/ChristopherVR/ooxml/commit/86b43a497b5effa071b25e73dab91ab4bb18c296))
- **chart:** Save structural edits with fresh workbook ranges ([99d0a3e](https://github.com/ChristopherVR/ooxml/commit/99d0a3e11ff95d002feb3a6060faa2eac3f6057b))
- **chart:** Share resolved appearance conversions across hosts ([f26c9ff](https://github.com/ChristopherVR/ooxml/commit/f26c9ffa072db97ae8632c5e97de960821d3cf8f))
- **chart:** Support structural ChartEx data edits across hosts ([8fd8d15](https://github.com/ChristopherVR/ooxml/commit/8fd8d15729d3c8347c8090451f2fefd420e03c4a))
- **chart:** Share standalone rich text formatting edits ([829764b](https://github.com/ChristopherVR/ooxml/commit/829764b41480dd4f91f7609cfc1d1071e6117de6))
- **chart:** Share appearance and chart family save operations ([e1b4f4a](https://github.com/ChristopherVR/ooxml/commit/e1b4f4ae337a2b0b99b9a127219dbbd4e7392109))
- **ui:** Edit ChartEx charts in Word and Excel ([35ca2bd](https://github.com/ChristopherVR/ooxml/commit/35ca2bd824525a67220c533b6487b604118526b2))
- **diagram:** Attach generated caches in Word and Excel ([0ba0947](https://github.com/ChristopherVR/ooxml/commit/0ba09477b7c5a6b251dd607d0775feec4655abf0))
- **chart:** Share chart text layout and point label saves ([a638df2](https://github.com/ChristopherVR/ooxml/commit/a638df2ea8d702b1595b96bddf668a94dc9946dc))
- **chart:** Split secondary series without changing targets ([cd1d2d5](https://github.com/ChristopherVR/ooxml/commit/cd1d2d5e3fb74bdb1ae7b05f1b2a0836e7ae34c2))
- **chart:** Share chart chrome and protection edits ([9d59053](https://github.com/ChristopherVR/ooxml/commit/9d590537db83f652b66a8e7c9431ca6b0f640c86))
- **chart:** Create extended charts through shared operations ([5a8ece7](https://github.com/ChristopherVR/ooxml/commit/5a8ece72b122382e57f8648c8c58a17dec8e5a09))
- **pptx:** Save extended chart families through the core ([f5c1091](https://github.com/ChristopherVR/ooxml/commit/f5c10914458e9cd31e92d6efdfd156f77de40dd0))
- **pptx:** Plan shared analysis and point chart saves ([3ab4c64](https://github.com/ChristopherVR/ooxml/commit/3ab4c6462e18ef7a24f35322f7b424337a668384))
- **chart:** Preserve series targets across combo type edits ([d991ecb](https://github.com/ChristopherVR/ooxml/commit/d991ecb51d855cec58efd752f7c959a8d5346f32))
- **chart:** Share axis labels and plot decorations ([0838fa8](https://github.com/ChristopherVR/ooxml/commit/0838fa8e6832d6442cec0f9a71e0a83051a5581d))
- **chart:** Edit rich title runs and typed data vectors ([a3b688e](https://github.com/ChristopherVR/ooxml/commit/a3b688e38ccecdf64d99856df1bed8a33e2866e6))
- **chart:** Share extended chart style and axis editing ([906594d](https://github.com/ChristopherVR/ooxml/commit/906594d527d0c472cd5435f60049fe0f3e1e4a2b))

### Bug Fixes

- **chart:** Preserve source content across chart consumers ([1ce74e9](https://github.com/ChristopherVR/ooxml/commit/1ce74e92f8864a046f3ef756b35bf8568c685c5b))
- **ui:** Localize unsupported chart diagnostics ([ce1c25b](https://github.com/ChristopherVR/ooxml/commit/ce1c25b09a209bde41cfffc7f0104e028f3f15a0))
- **diagram:** Report partial interpreted preview capabilities ([ea9e474](https://github.com/ChristopherVR/ooxml/commit/ea9e4746aa826a00a8bc49ac58852687e62eaf12))
- **chart:** Preserve resolved gradient focus geometry ([0db31bf](https://github.com/ChristopherVR/ooxml/commit/0db31bf6be311d50eceb9aae66b809c15a9ca48c))
- **chart:** Retain histogram semantics when switching layouts ([95e9a75](https://github.com/ChristopherVR/ooxml/commit/95e9a75440adaf743bc3c76d399f2b39e40b662e))
- **pptx:** Preserve chart label defaults and retry workbook writes ([78e8efb](https://github.com/ChristopherVR/ooxml/commit/78e8efbe56ff2000e4d189657d7cc972057fd50f))
- **pptx:** Save ChartEx label content flags through the core ([88309ed](https://github.com/ChristopherVR/ooxml/commit/88309edce7d247d068fd9934cbf79990b40ea081))
- **chart:** Preserve source attributes and reuse workbook writes ([4a5f40b](https://github.com/ChristopherVR/ooxml/commit/4a5f40b51644afcb8fdc8690e14a89c41fc5b5bd))
- **pptx:** Refresh chart adapters after saving shared models ([fdebf79](https://github.com/ChristopherVR/ooxml/commit/fdebf796a8168693c678a9889d2b9b1135079f1e))
- **chart:** Activate newly allocated workbook data sheets ([7767080](https://github.com/ChristopherVR/ooxml/commit/77670803f1e87ffdab709138f57f4850e2946e50))
- **pptx:** Declare chart refresh across runtime mixins ([5f880e6](https://github.com/ChristopherVR/ooxml/commit/5f880e639b16111c9b591a6cb909a07d6d3f5607))
- **chart:** Accept host-allocated picture preview sources ([08fe91b](https://github.com/ChristopherVR/ooxml/commit/08fe91b613a007141ec2291a458a6d02cb6f61ab))
- **chart:** Preserve authored paint and typed category edits ([547e5c0](https://github.com/ChristopherVR/ooxml/commit/547e5c069fdbeb351e5a8fcddbcb67f790a2b677))
- **chart:** Preserve rich axis title style projection ([b5d5b7a](https://github.com/ChristopherVR/ooxml/commit/b5d5b7a728785576550957ecd07c202ad36ede0e))
- **pptx:** Default SmartArt reflow to its local origin ([ae8a59b](https://github.com/ChristopherVR/ooxml/commit/ae8a59b43dbf4dcfdec3d199cc0735b09f1d65ec))
- **pptx:** Converge when two clients seed an empty room ([#217](https://github.com/ChristopherVR/ooxml/issues/217)) ([ee06f53](https://github.com/ChristopherVR/ooxml/commit/ee06f5389a9f277704640e4efaa567b3d5718507))

### Refactor

- **pptx:** Read ChartEx facts through the neutral model ([f78b582](https://github.com/ChristopherVR/ooxml/commit/f78b58266a5819121f92b9f954fdd5162b4c0eff))
- **pptx:** Project classic chart paint from neutral models ([76dbdc6](https://github.com/ChristopherVR/ooxml/commit/76dbdc6dc0ba1c3afc8fe98ba92f482abfdcccd2))

### Testing

- **pptx:** Verify native classic edits and embedded data ([bfe4833](https://github.com/ChristopherVR/ooxml/commit/bfe4833a60e73d5cca7f36bbff44984b1c3e97a8))
- **pptx:** Compare authored ChartEx visibility and scaling ([5748e23](https://github.com/ChristopherVR/ooxml/commit/5748e234bbe1919b522479f440440457267c4abf))

### Styling

- **chart:** Apply workspace formatting to chart tests ([b3f3a08](https://github.com/ChristopherVR/ooxml/commit/b3f3a0887eaff025d3fd7bf88cd288977df4121f))

## [1.28.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.28.0) - 2026-10-26

### Features

- **pptx:** Let hosts bound deck loads with limits ([#216](https://github.com/ChristopherVR/ooxml/issues/216)) ([58a5540](https://github.com/ChristopherVR/ooxml/commit/58a5540075982935d91cbc9c97a5c5d66359a180))
- **pptx:** Decode embedded fonts on first use ([#209](https://github.com/ChristopherVR/ooxml/issues/209)) ([a1c313a](https://github.com/ChristopherVR/ooxml/commit/a1c313ab23421786f632f95927735a7c2e89bbb1))

### Dependencies

- **deps:** Bump production minor and patch dependencies ([#213](https://github.com/ChristopherVR/ooxml/issues/213)) ([3cfdd01](https://github.com/ChristopherVR/ooxml/commit/3cfdd016aa61cacb0540491c5ab13974e32f8e1e))

### Chores

- **deps-dev:** Bump development minor and patch dependencies ([#215](https://github.com/ChristopherVR/ooxml/issues/215)) ([a445b3e](https://github.com/ChristopherVR/ooxml/commit/a445b3e3cc2191341063c799768c5aad13981751))

## [1.27.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.27.2) - 2026-10-26

### Performance

- **pptx:** Share package part reads within one load ([#207](https://github.com/ChristopherVR/ooxml/issues/207)) ([a6d7f82](https://github.com/ChristopherVR/ooxml/commit/a6d7f82c8941cb41e1340f672b2e1c5939ed0609))

## [1.27.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.27.1) - 2026-10-26

### Bug Fixes

- **pptx:** Keep comment @-mentions on their text through edits, trims and saves ([#206](https://github.com/ChristopherVR/ooxml/issues/206)) ([09a420f](https://github.com/ChristopherVR/ooxml/commit/09a420fb44364fff04df9aa5550684519bec02cd))

## [1.27.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.27.0) - 2026-10-25

### Features

- **pptx:** Let hosts block external content with allowExternalContent ([#201](https://github.com/ChristopherVR/ooxml/issues/201)) ([903c8e2](https://github.com/ChristopherVR/ooxml/commit/903c8e201dbd36252a5e82a388dcb59e30f3afc4))

## [1.26.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.26.1) - 2026-10-25

### Bug Fixes

- **pptx:** Save hyperlinks to their current targets ([#204](https://github.com/ChristopherVR/ooxml/issues/204)) ([371fe79](https://github.com/ChristopherVR/ooxml/commit/371fe799d88e4158fb7ed895a1e32b0c9b67682e))

## [1.26.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.26.0) - 2026-10-25

### Features

- **xlsx:** Read a worksheet's rows without loading the workbook ([45eabde](https://github.com/ChristopherVR/ooxml/commit/45eabdebdd9e9b674007c83a9a67762d01ad672c))
- **pptx:** Let theme scheme edits name the parts they write ([51b741e](https://github.com/ChristopherVR/ooxml/commit/51b741e66bd0684edd5c44df9a5755a2885368ac))
- **pptx:** Read a theme part's format scheme with its other schemes ([868cb75](https://github.com/ChristopherVR/ooxml/commit/868cb758e84577dac0641f46eff3dad00203baa8))
- **pptx:** Put back a format scheme a theme part held ([6bcd4bb](https://github.com/ChristopherVR/ooxml/commit/6bcd4bba33314cbd9626c727df9a1b932d282230))
- **pptx:** Let the editor history forget steps it cannot restore ([a2d0a9c](https://github.com/ChristopherVR/ooxml/commit/a2d0a9ccf257647bc03bcf14f1981c78a49a5381))

### Bug Fixes

- **pptx:** Run the saves of one handler one at a time ([#184](https://github.com/ChristopherVR/ooxml/issues/184)) ([4e9353f](https://github.com/ChristopherVR/ooxml/commit/4e9353fc82d3d3ae8fd1865bc40e157465d850f5))
- **pptx:** Resolve master and layout backgrounds through their master ([c6da218](https://github.com/ChristopherVR/ooxml/commit/c6da218afe8f162ffb361d14b7dea7502c95a19e))
- **pptx:** Keep theme state on the part a switched master uses ([c806787](https://github.com/ChristopherVR/ooxml/commit/c8067874618784de1908cd81c3b5e8affda800cf))

### Performance

- **xml:** Read a fragment's child elements one at a time ([9ce77d4](https://github.com/ChristopherVR/ooxml/commit/9ce77d47f951b9e2b1183df0dac82675b6dd843c))
- **xlsx:** Read a worksheet's cell data one row at a time ([eab7423](https://github.com/ChristopherVR/ooxml/commit/eab7423eb5fba0031f1b1524d58a1a6f2a507c43))
- **xlsx:** Read shared strings without building a dom ([7cb2ec6](https://github.com/ChristopherVR/ooxml/commit/7cb2ec6fb3fa673d8f83433868f1f12afb48e4a4))

### Refactor

- **opc:** Read a guarded zip entry as a stream of chunks ([472fa92](https://github.com/ChristopherVR/ooxml/commit/472fa927be4d4dafb2b625834b30109af8c28a4a))
- **xlsx:** Share the number format view of the automation reads ([c3811da](https://github.com/ChristopherVR/ooxml/commit/c3811daeda4a9d280a47a9873fb9cd1a77fb32e2))

### Testing

- **pptx:** Give the two-themes deck parts with their own script faces ([7fe8fc7](https://github.com/ChristopherVR/ooxml/commit/7fe8fc705d55efa439df9fe61334c9c31737c9ae))
- **pptx:** Give the two-themes deck its own line and effect styles ([c42c3d5](https://github.com/ChristopherVR/ooxml/commit/c42c3d5d56cf4cb4fd3317ca369d0972f4298c63))

## [1.25.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.25.2) - 2026-10-24

### Bug Fixes

- **docx:** Paint page-view shapes without the chart frame's clip ([a07593b](https://github.com/ChristopherVR/ooxml/commit/a07593b5148ba870babdccd493dd8be826cd887a))

## [1.25.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.25.1) - 2026-10-23

### Bug Fixes

- **xlsx:** Close the open code scanning alerts in core ([0f6b643](https://github.com/ChristopherVR/ooxml/commit/0f6b64306e57958a097caaf7085d63479766acb3))

### Testing

- **pptx:** Copy fixture Buffers by value in the chart save harnesses ([#181](https://github.com/ChristopherVR/ooxml/issues/181)) ([90ce9e4](https://github.com/ChristopherVR/ooxml/commit/90ce9e4704be388ef1ee8723c0b745c3457f07e7))

## [1.25.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.25.0) - 2026-10-23

### Features

- **chart:** Model pie-of-pie split options and date axis time units ([82e3a08](https://github.com/ChristopherVR/ooxml/commit/82e3a08de62696cdd1632a07783b78019ed8e91b))
- **chart:** Add neutral chart edit operations over ChartSpace ([af3c35b](https://github.com/ChristopherVR/ooxml/commit/af3c35bc9fb61833dd94aec813d8d7a16829d733))
- **drawingml:** Add the neutral rich text body model, reader and writer ([14539db](https://github.com/ChristopherVR/ooxml/commit/14539dba2f3f8018d73dd956fb25b61d385f36a5))
- **diagram:** Share smartart node text projection and reconciliation ([a284df7](https://github.com/ChristopherVR/ooxml/commit/a284df74bc9a1dee5003be0c7b3e9df4b44b5a9c))
- **diagram:** Expose smartart node paragraphs to word and excel ([c48a282](https://github.com/ChristopherVR/ooxml/commit/c48a2821587f86bfcfd58722f06f71e00834539f))
- **chart:** Add the neutral chart data sheet model ([a681ccb](https://github.com/ChristopherVR/ooxml/commit/a681ccb4b39eef5af6a419cc340029f7bd13eb56))
- **pptx:** Export the one default undo depth ([9320c81](https://github.com/ChristopherVR/ooxml/commit/9320c81872b1508d79293b5abddc5e9abf7136db))
- **diagram:** Add the product-neutral SmartArt gallery catalogue ([219e709](https://github.com/ChristopherVR/ooxml/commit/219e709651e480cd7e6be0c26625d5933b3699be))
- **diagram:** Resolve cached smartart drawing shapes into a neutral view ([cba3609](https://github.com/ChristopherVR/ooxml/commit/cba360940c0ed00270917b2d56f5456055e10ea3))
- **chart:** Add format-target edits and typed chart edit intents ([10e1ee3](https://github.com/ChristopherVR/ooxml/commit/10e1ee3536407edc388f1ed9a4fba97632ad17b6))
- **xlsx:** Format charts in the shared chart Format pane ([f1b7e30](https://github.com/ChristopherVR/ooxml/commit/f1b7e309b76ee19828f3a83a4f8e5a43851c93a1))
- **pptx:** Save chart title and legend edits through writeChartSpace ([f29502f](https://github.com/ChristopherVR/ooxml/commit/f29502fcf5ace041780d0fbd413fb180fad38fbc))
- **pptx:** Save chart axis edits through writeChartSpace ([457eeaf](https://github.com/ChristopherVR/ooxml/commit/457eeaf1c7517380ef901d985ce96a923a008da7))
- **pptx:** Save chart series data edits through writeChartSpace ([e2c156b](https://github.com/ChristopherVR/ooxml/commit/e2c156b34224b743c2355c240e57c0973d931e17))
- **chart:** Move the embedded workbook writer into chart/workbook ([b766e1b](https://github.com/ChristopherVR/ooxml/commit/b766e1bbc67fdde7959c5c5b06bde46e41e07ccd))
- **docx:** Edit, insert and save charts through the shared chart core ([9dd3b0b](https://github.com/ChristopherVR/ooxml/commit/9dd3b0bdd3a2f6247960daf6be136ccea037b34f))
- **ui:** Insert and edit Word charts on the shared chart elements ([3227a15](https://github.com/ChristopherVR/ooxml/commit/3227a15a57ff0da6c6deb6bcd5511f734281a456))
- **chart:** Share the chart design galleries and add quick layouts ([c95c89a](https://github.com/ChristopherVR/ooxml/commit/c95c89aab3ac5cdd6cdb500e033d0b799533343e))
- **xlsx:** Add chart styles and quick layout to chart design ([a16785a](https://github.com/ChristopherVR/ooxml/commit/a16785aeb35dc33a4476c18589bb8b8287185879))
- **chart:** Apply chart data sheet edits to a chart space ([d181cda](https://github.com/ChristopherVR/ooxml/commit/d181cda21ad1c87b7b20e3a7476754b455baea43))
- **xlsx:** Read and write the chart space of an embedded workbook ([e54fd8f](https://github.com/ChristopherVR/ooxml/commit/e54fd8f90e8fe637f3d57b59a182fb88a99c7691))
- **chart:** Model, parse and write chartex parts ([07f1d0f](https://github.com/ChristopherVR/ooxml/commit/07f1d0f99ef2a3c0132feedd9c2d626045938985))
- **chart:** Add neutral chartex edit operations ([a48f991](https://github.com/ChristopherVR/ooxml/commit/a48f991b83c83ab411040f6fd7ca44bd8a24ad19))
- **pptx:** Save chartex edits through writeChartExSpace ([b4b7ca6](https://github.com/ChristopherVR/ooxml/commit/b4b7ca6ec1eb9201777419197db363ad868eaeb3))
- **diagram:** Write edits back into an existing smartart data part ([2393535](https://github.com/ChristopherVR/ooxml/commit/23935356efb880f8963bd3b03cc04a67f1bb0b27))
- **docx:** Edit, insert and save smartart ([0821917](https://github.com/ChristopherVR/ooxml/commit/0821917640adefcdc30bedd980e3c4382a390eb9))
- **docx:** Change smartart layouts and draw diagrams without a cache ([5758d49](https://github.com/ChristopherVR/ooxml/commit/5758d49d2bd307b5cbaa663392660365ea2567c6))
- **ui:** Edit and insert smartart in the word editor ([228f6b3](https://github.com/ChristopherVR/ooxml/commit/228f6b365b1343b53451670c4cc4a97f997ce179))
- **docx:** Name the chart Format Selection ribbon action ([40cc6e0](https://github.com/ChristopherVR/ooxml/commit/40cc6e07d06b179e3e57c3155555384bef79155a))
- **xlsx:** Edit, insert and save smartart ([fdfc91b](https://github.com/ChristopherVR/ooxml/commit/fdfc91b03ba214931c0123c4f4d0fafaa5a4e8e3))
- **xlsx:** Smartart ui strings, glyphs and the active smartart ([ccaa2bf](https://github.com/ChristopherVR/ooxml/commit/ccaa2bf1e3784faba3a34970c1d92db85a4a1ed2))
- **chart:** Keep unmodelled chart-space children in edited parts ([3b4e506](https://github.com/ChristopherVR/ooxml/commit/3b4e5064d421af3f6ad1a3ee37132dd93e60b79c))
- **xlsx:** Edit charts over their ChartSpace ([c5cc9ae](https://github.com/ChristopherVR/ooxml/commit/c5cc9ae412710282e3e914901822de0f983cdade))
- **ui:** Read the Excel chart Format pane from ChartSpace ([7e7717c](https://github.com/ChristopherVR/ooxml/commit/7e7717ced6b37c0a5661f7b7ca13fc3f70a08dd8))
- **chart:** Keep band formats and picture options verbatim ([502f3a4](https://github.com/ChristopherVR/ooxml/commit/502f3a4ac646fce0b79fcf4a0eaf796758eaa704))
- **pptx:** Expose smartart add shape before and above ([9427df7](https://github.com/ChristopherVR/ooxml/commit/9427df74947c45b487f944c33f33c629f5264753))
- **diagram:** Share the outline levels of a diagram's nodes ([d20e8cf](https://github.com/ChristopherVR/ooxml/commit/d20e8cf0bcfe2b9b8c5c6e06f5701adb0ef68673))

### Bug Fixes

- **chart:** Drop an unused import from the title edits ([ecb2f09](https://github.com/ChristopherVR/ooxml/commit/ecb2f0985cc5e487d51c1111859dff2a5e644bfb))
- **chart:** Keep the chart data table in line with written cells ([67387d4](https://github.com/ChristopherVR/ooxml/commit/67387d47ead5b31431143f1514b139a7728ae5be))
- **pptx:** Read bare chartex elements and named axis units ([d0db2ca](https://github.com/ChristopherVR/ooxml/commit/d0db2caf07721b154a404bbd0158867c352be3e2))
- **xlsx:** Never rewrite a chart part the model cannot carry ([ac136f7](https://github.com/ChristopherVR/ooxml/commit/ac136f7319080e129106b452504ca915310367f3))

### Other

- Neutral chart edit operations (wave6-3) ([6c283c3](https://github.com/ChristopherVR/ooxml/commit/6c283c3b863b75ae00ef407db1903c42b9785212))
- Neutral text model and shared smartart node text (wave6-4) ([10b6a35](https://github.com/ChristopherVR/ooxml/commit/10b6a359d10de68064ef8d0f525227d77631be93))
- Shared chart data sheet (wave6-5) ([b546a73](https://github.com/ChristopherVR/ooxml/commit/b546a73c0eff334308473e8d970e72cd674534e0))
- Pptx headless controllers (wave6-2) ([41dc33b](https://github.com/ChristopherVR/ooxml/commit/41dc33be23af816e33e08983f29e08621d5ae32f))
- Shared smartart picker and insert dialogs (wave6-6) ([60c4372](https://github.com/ChristopherVR/ooxml/commit/60c437219dc3e495238bb0760e17a8036e511f41))
- Smartart drawing view, edit operations and data writer (wave6-8) ([c2fe92b](https://github.com/ChristopherVR/ooxml/commit/c2fe92b05f243b5d5a9af2aed867a26957095bbd))
- Shared chart format pane (wave6-7) ([0324c80](https://github.com/ChristopherVR/ooxml/commit/0324c80633332e602ce813bc64b0e231ab6b64af))
- Pptx chart save through writeChartSpace (wave6-9) ([5ea372f](https://github.com/ChristopherVR/ooxml/commit/5ea372f859ced6b11455e8e09a0425793cf7cd67))
- Word chart editing (wave6-11) ([45ecd4b](https://github.com/ChristopherVR/ooxml/commit/45ecd4b144f4195cfa4cbe85763b87fbca162470))
- Shared chart design galleries and Visio chart editing (wave6-14) ([692e476](https://github.com/ChristopherVR/ooxml/commit/692e4763f28083d3d280b78a2e1a73e13f77499b))
- Neutral chartex model, parser, writer and edits (wave6-15) ([933b9c9](https://github.com/ChristopherVR/ooxml/commit/933b9c9bd78f3fb2825f2b5233b525791004f296))
- Bring wave6-integration into wave6-13 ([0b881ed](https://github.com/ChristopherVR/ooxml/commit/0b881ed1a85fe81295e0e68f7f92bd137e65f91b))
- Word SmartArt editing (wave6-13) ([751ba15](https://github.com/ChristopherVR/ooxml/commit/751ba157ca578e8ff6b57371a243180101ed562e))
- Word chart Format pane, chart resizing and shared pane translations (wave6-17) ([d6ac348](https://github.com/ChristopherVR/ooxml/commit/d6ac3489fd3e8ed959f4978b4de8fd4674ee71b3))
- Excel SmartArt editing on the shared diagram core (wave6-20) ([c5fdb99](https://github.com/ChristopherVR/ooxml/commit/c5fdb9919cfce94ae9daac4d1079ca235c0c5183))
- Excel chart editing over ChartSpace (wave6-18) ([ce75f7f](https://github.com/ChristopherVR/ooxml/commit/ce75f7faba40314ebc8c6de2a43c757328aa4c40))
- Pptx SmartArt text pane on the shared element (wave6-19) ([e025597](https://github.com/ChristopherVR/ooxml/commit/e025597647c9b19da2c8a308e0cc44734c569c4d))
- Bring origin/main into wave 6 ([2fedfaa](https://github.com/ChristopherVR/ooxml/commit/2fedfaae708c279044fdf86ea192315e366f80da))

### Refactor

- **xlsx:** Edit chart paint through the shared chart edit core ([95b9899](https://github.com/ChristopherVR/ooxml/commit/95b989944abb42ac2b4488dab4207eaecb0793bd))
- **drawingml:** Densify list style levels without self-assignment ([17276de](https://github.com/ChristopherVR/ooxml/commit/17276de4cc32eecc5a03de995e21aadd1d03a1af))
- **diagram:** Move smartart node operations and reflow to diagram ([bd35fff](https://github.com/ChristopherVR/ooxml/commit/bd35fff8ddee181f47358bc5a96a3969b2f330fa))
- **diagram:** Move the fabricated smartart data part writer ([d6fd6da](https://github.com/ChristopherVR/ooxml/commit/d6fd6daf55eeaefdfe3c32e772ea9b2423179998))
- **docx:** Move drawing patches and the chart run out of write-drawing ([2836055](https://github.com/ChristopherVR/ooxml/commit/2836055d0bbb5e8169e9d79cbc1d407764fca8c9))
- **chart:** Build the chartex summary from the neutral model ([78ee4b0](https://github.com/ChristopherVR/ooxml/commit/78ee4b0ab816d0338b8615834ba9bbf09c43b8cc))
- **chart:** Split the chartex axis parser and share the test part ([a514e2f](https://github.com/ChristopherVR/ooxml/commit/a514e2f8a8c655b9e3e1f67c9da23234504c4cf6))
- **diagram:** Move built-in smartart definitions to diagram/builtin ([d673145](https://github.com/ChristopherVR/ooxml/commit/d6731456c840ef85032e490f60c3492b36cd7445))
- **ui:** Ship the chart Format pane's own translations ([d6c3d65](https://github.com/ChristopherVR/ooxml/commit/d6c3d6539cf8f28ba5032959a7e2bbd0076f15ae))
- **diagram:** Share smartart node edits, tree order and inserts ([42b3ba1](https://github.com/ChristopherVR/ooxml/commit/42b3ba18f9b3369d3c69ae4615d755daaeb966fa))
- **diagram:** Share the smartart ui strings with every product ([b96c393](https://github.com/ChristopherVR/ooxml/commit/b96c393e820e88317bda0dea1ab25eb9e20b8b26))
- **xlsx:** Use the shared Format pane dictionary for chart captions ([be7364f](https://github.com/ChristopherVR/ooxml/commit/be7364fb33ba7d0a1c1c48435efe7d6afbbdd8fa))

### Testing

- **pptx:** Prove neutral chart edits load as pptx chart edits ([8ac6160](https://github.com/ChristopherVR/ooxml/commit/8ac616029886e87f6c76b829297b574f63742519))
- **pptx:** Pin smartart text parity with the neutral text model ([a7ffb36](https://github.com/ChristopherVR/ooxml/commit/a7ffb36b635521e0aaa756747f6283df3611aa32))
- **pptx:** Add the chart save harness for the neutral writer ([974c497](https://github.com/ChristopherVR/ooxml/commit/974c497dd6fc8945596bcb9b8ca04ad6dd7a1eb0))
- **docx:** Neutral author in the word smartart fixture ([e2189ef](https://github.com/ChristopherVR/ooxml/commit/e2189ef0f5cdcede5562c50d2e92a8d049a30666))
- **pptx:** Leave workbook-dependent label flags out of the save harness ([79297e5](https://github.com/ChristopherVR/ooxml/commit/79297e52145624fde9a1fb27c9c09ab7ae3323fa))
- **docx:** Check formatted and resized charts in Word acceptance ([ea06fb4](https://github.com/ChristopherVR/ooxml/commit/ea06fb4ba762089dd65c3fbdcf55bab79d9615bf))
- **xlsx:** Probe excel smartart caching and accept saved edits ([c6a6d6e](https://github.com/ChristopherVR/ooxml/commit/c6a6d6e2d9363bd57fa6f0ac444b24f4803f13e1))
- **xlsx:** Type the smartart save tests strictly ([572f7ee](https://github.com/ChristopherVR/ooxml/commit/572f7eef78ca6aba21951abc636071a788d9b593))

### Chores

- Format files the wave 6 merges left unformatted ([77bb7eb](https://github.com/ChristopherVR/ooxml/commit/77bb7eba1e3ed7984525ea862a189ac7d467f7dd))

## [1.24.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.24.3) - 2026-10-23

### Bug Fixes

- **core:** Copy Node Buffer views by value before parsing them ([#178](https://github.com/ChristopherVR/ooxml/issues/178)) ([16b3a66](https://github.com/ChristopherVR/ooxml/commit/16b3a66f5a83cf9ba198d151745c208214961021))

## [1.24.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.24.2) - 2026-10-22

### Bug Fixes

- **docx:** Follow-up fixes for content controls in table cells ([#166](https://github.com/ChristopherVR/ooxml/issues/166)) ([47b0e0f](https://github.com/ChristopherVR/ooxml/commit/47b0e0ffde6a022b40969936acb9c734de4cb8cc))
- **docx:** Keep a protected form's text field values unformatted ([#167](https://github.com/ChristopherVR/ooxml/issues/167)) ([cb21dff](https://github.com/ChristopherVR/ooxml/commit/cb21dff2988184e192b30192b807ff037a1e894e))

## [1.24.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.24.1) - 2026-10-22

### Bug Fixes

- **pptx:** Inject the .ppt svg rasteriser and move it to pptx/node ([be73b10](https://github.com/ChristopherVR/ooxml/commit/be73b10464c4629ebffa86d631b086e46a42fbe3))

### Testing

- **ci:** Check packed browser entries for node-only modules ([0420bef](https://github.com/ChristopherVR/ooxml/commit/0420bef6f98e8718a9051bc4a945980a57edf435))

## [1.24.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.24.0) - 2026-10-22

### Features

- **visio:** Resolve shared formula references by shape key ([2626b3c](https://github.com/ChristopherVR/ooxml/commit/2626b3c9dc0614787aaa7005eaa1a37494e1b759))
- **embedding:** Add the embedding area for host integration contracts ([0c4d714](https://github.com/ChristopherVR/ooxml/commit/0c4d714f4ca093fd3597e56c3c59203ae420e3a6))
- **embedding:** Add the host-owned document storage contract ([fd56d0c](https://github.com/ChristopherVR/ooxml/commit/fd56d0c6e58f06c6a153f22d7a40ff99ec593fa7))
- **visio:** Add file-command and host-owned storage to the viewer ([0c8e284](https://github.com/ChristopherVR/ooxml/commit/0c8e284015fe1cc1b895c840900482ba12f8cda4))
- **embedding:** Add the shared customization contract ([be5155d](https://github.com/ChristopherVR/ooxml/commit/be5155d20cc191cd2dd95189d53130e5979d71a7))
- **docx:** Take the shared customization contract in <docx-editor> ([65f05d3](https://github.com/ChristopherVR/ooxml/commit/65f05d3d70cc28e6633f300fb4758aca7ba34184))
- **visio:** Take the shared customization contract in <visio-viewer> ([3a6bb30](https://github.com/ChristopherVR/ooxml/commit/3a6bb305b8ac04f0942b40e8cdfbd887093c6112))
- **xlsx:** Take the shared customization contract in <xlsx-editor> ([f96a544](https://github.com/ChristopherVR/ooxml/commit/f96a5449a6a36fba59997197b484ddefb4f2d8e8))
- **embedding:** Tidy menu separators around hidden entries ([c4e6101](https://github.com/ChristopherVR/ooxml/commit/c4e6101b620e8ef9bc1c71387203232833015cf0))
- **xlsx:** Offer host menu commands on header and sheet-tab menus ([ebef1b8](https://github.com/ChristopherVR/ooxml/commit/ebef1b8a1102c568b1a7a89ab5c3390f7887aa82))
- **visio:** Accept readOnly as the inverse of canEdit ([fbc325b](https://github.com/ChristopherVR/ooxml/commit/fbc325be8c9c12a7c2e4a3affd7af2428ba4ed49))
- **embedding:** Land the host customization, read-only and storage contracts ([822a6a0](https://github.com/ChristopherVR/ooxml/commit/822a6a073840b9e9d1671476542322b28332dc42))
- **automation:** Run the document tools against open editors ([6a45ebc](https://github.com/ChristopherVR/ooxml/commit/6a45ebc3651a21739b5e18e7758395c866656198))

### Bug Fixes

- **xlsx:** Hide context-menu entries whose action is hidden ([f28dbf8](https://github.com/ChristopherVR/ooxml/commit/f28dbf85271455c1151587d475794b4cf167c2e6))
- **xlsx:** Use the shared menu separator rule and test the locks ([9f07a35](https://github.com/ChristopherVR/ooxml/commit/9f07a35cd83bd6ae64bc9300f9c7220879b29a91))

### Other

- Integrate the customization contract into host storage ([629554b](https://github.com/ChristopherVR/ooxml/commit/629554b3030728bfe16e11ac8ae5b2530bb28a17))
- Bring origin/main into the embedding work ([a3711a1](https://github.com/ChristopherVR/ooxml/commit/a3711a14049a2cd11b994e76eafec039db2dc2de))

### Performance

- **visio:** Reuse document-level data across page reads ([2f228f2](https://github.com/ChristopherVR/ooxml/commit/2f228f210bb39a02644033a30e78f09524d09948))

## [1.23.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.23.0) - 2026-10-22

### Features

- **collab:** Add a confirmable write-back scheduler ([0bc822e](https://github.com/ChristopherVR/ooxml/commit/0bc822ec620c55f7a0394ca8d685a60df31483a4))
- **visio:** Merge collaboration per cell, master and media ([46dabbc](https://github.com/ChristopherVR/ooxml/commit/46dabbc72a2ca7a0dbab0d4fda6b1bd6d4bb031e))
- **visio:** Confirm owner write-back and report its status ([ef58158](https://github.com/ChristopherVR/ooxml/commit/ef5815875434f3ce62ef0f743a16c568e8a25e45))

### Bug Fixes

- **visio:** Drop unused collab imports and type the merge spec's viewer ([74857ee](https://github.com/ChristopherVR/ooxml/commit/74857ee1d74b501d0ec0b681025e2a6879483890))

### Documentation

- Fix stale paths, counts and provenance in area docs ([95ad5db](https://github.com/ChristopherVR/ooxml/commit/95ad5db34b977df09e9a563b6ac72305cddd8ae7))
- Point script, e2e and plan references at real paths ([eec05e2](https://github.com/ChristopherVR/ooxml/commit/eec05e293e6149c0ecf2dd3c863694721949294a))

## [1.22.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.22.0) - 2026-10-22

### Features

- **automation:** Define word, excel and visio tools once in core ([bed1839](https://github.com/ChristopherVR/ooxml/commit/bed18392fec1f07fa9a0c1eabf8a7c1bb25b0387))
- **automation:** Propose xlsx edits as a reviewable diff ([0e13837](https://github.com/ChristopherVR/ooxml/commit/0e13837c6fdf0766e21aa8a31ef69737df8ab203))
- **automation:** Add xlsx_propose_edits and xlsx_apply_proposal tools ([8c7500d](https://github.com/ChristopherVR/ooxml/commit/8c7500df317f1cffa3016705369e52b0a5ad0218))
- **xlsx:** Report validation, host dialogs and state in surface props ([11ce627](https://github.com/ChristopherVR/ooxml/commit/11ce6271694e47c6fccd3d40040a44d1ae8ca4c9))
- **visio:** Let a host mark the edit history saved ([3af10a5](https://github.com/ChristopherVR/ooxml/commit/3af10a574fa5b842faaa450c6865de45e340ece4))
- **pptx:** Define the powerpoint tools as shared automation tools ([88acafd](https://github.com/ChristopherVR/ooxml/commit/88acafd82419de2cefbebd4b91b935c378f8c772))
- **collab:** Add auth token and webrtc to the embedding contract ([395e429](https://github.com/ChristopherVR/ooxml/commit/395e42961152f5725bf75bd2f0bd424f5e6f6f70))
- **visio:** Merge collaboration per shape, with cursors and write-back ([3d1564c](https://github.com/ChristopherVR/ooxml/commit/3d1564caa98d86b97bd7a384bd9d11fe533435f7))

### Bug Fixes

- **pptx:** Render flowChart connector presets as shapes, not lines ([978593a](https://github.com/ChristopherVR/ooxml/commit/978593a0d0067d97105fd98b8d640dc929ec9f2b))
- **pptx:** Paint picture fills inherited from layout placeholders ([71b8196](https://github.com/ChristopherVR/ooxml/commit/71b81964ca4b19ef9cc143fa970479614426bd9d))

## [1.21.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.21.0) - 2026-10-21

### Features

- **opc:** Name the check a zip package failed ([5125361](https://github.com/ChristopherVR/ooxml/commit/5125361f7787c1edf9863ccf85d0666a56610d1b))
- **xml:** Throw a typed error when a part breaks a parse limit ([40e73f6](https://github.com/ChristopherVR/ooxml/commit/40e73f6e0ddb045ef5a3b960e26cfc07a1fc6d45))
- **xlsx:** Let callers raise the workbook load limits ([19b3eb4](https://github.com/ChristopherVR/ooxml/commit/19b3eb4cb0cf0974529a67ea8e06b459a9dc7cf7))
- **xlsx:** Add csv import options and report lossy conversions ([29e1bb4](https://github.com/ChristopherVR/ooxml/commit/29e1bb4bbedd47e1918248e3f656738166d12636))
- **docx:** Remove temporary content controls after an edit ([d681196](https://github.com/ChristopherVR/ooxml/commit/d681196c9fd1aac6a58e053a5310476e4ab71c9a))
- **docx:** Restore content control placeholders from the glossary ([b40f123](https://github.com/ChristopherVR/ooxml/commit/b40f123e4fd8b5534013b6eded48dc119915a129))
- **docx:** Operate content controls around table cells ([4bfb1a8](https://github.com/ChristopherVR/ooxml/commit/4bfb1a800934130e984763aaae32396fd23dfea3))
- **docx:** Fill legacy form fields and honour forms protection ([8ab5a99](https://github.com/ChristopherVR/ooxml/commit/8ab5a99954432d51ddf8df92c4d6a7dba619de8e))
- **docx:** Leave sections excluded from forms protection editable ([28600f5](https://github.com/ChristopherVR/ooxml/commit/28600f5421c2e164fe079907e5aec05e469773c3))
- **docx:** Show the STYLEREF text of each page in Print Layout headers ([b82021a](https://github.com/ChristopherVR/ooxml/commit/b82021a062724fcdf96a45e88423f21b9382f380))
- **docx:** Refresh header STYLEREF results when a document is saved ([31837c3](https://github.com/ChristopherVR/ooxml/commit/31837c3fb1e2a7cb71e4ac7329381fbe9e486ef1))
- **docx:** Update body STYLEREF fields with Update Fields ([985b721](https://github.com/ChristopherVR/ooxml/commit/985b7216deea2cfc274a9294d578c696d39733ee))
- **docx:** Read the STYLEREF switch Word writes for chapter numbers ([2063b4f](https://github.com/ChristopherVR/ooxml/commit/2063b4f1415b532ee2e533ebfcc418a5ac603427))
- **xlsx:** Compare two workbooks by cells and structure ([cedde1b](https://github.com/ChristopherVR/ooxml/commit/cedde1bb090aacac7de7721e4f50031d2d8e617b))
- **xlsx:** Add a plain-text report of a workbook comparison ([b132bf4](https://github.com/ChristopherVR/ooxml/commit/b132bf4c3dd4e5cbba41531091ebc44e1f4b6902))
- **docx:** List the fill-in fields of a form with ids and labels ([9f672db](https://github.com/ChristopherVR/ooxml/commit/9f672dbf19e05cd9a4215a5212e8451d3a69aea2))
- **docx:** Fill form fields by id ([ea285e9](https://github.com/ChristopherVR/ooxml/commit/ea285e94d4d7b3fded55c9bc9a3a0d09b065c17a))
- **automation:** List and fill Word form fields from document bytes ([548ca2d](https://github.com/ChristopherVR/ooxml/commit/548ca2d53b2828bc69681e154e8bd668cfacf90b))

### Bug Fixes

- **chart:** Scale and draw series with very many points ([778a3e9](https://github.com/ChristopherVR/ooxml/commit/778a3e973b5d948e15ef2d0de6ac70a4243feb5a))
- **xlsx:** Save, group and navigate sheets with very many rows ([559d7d6](https://github.com/ChristopherVR/ooxml/commit/559d7d6cf6d1f00990f36343a565b1ab8ba980aa))
- **xlsx:** Insert timelines over pivots with many date records ([f79fb65](https://github.com/ChristopherVR/ooxml/commit/f79fb65308b1fbe23c634f19b400270e01d65ac9))
- **xlsx:** Write blocks taller than the call argument limit ([dc05f79](https://github.com/ChristopherVR/ooxml/commit/dc05f79779cb0555f2a42cf13e36f676bcfa1a7c))
- **xlsx:** Clear stored spills that their anchor no longer covers ([6e84afc](https://github.com/ChristopherVR/ooxml/commit/6e84afc62a414b49d9df1af09f13adb055b8ac92))
- **docx:** Add no folder entries to a saved package ([9688c30](https://github.com/ChristopherVR/ooxml/commit/9688c30da93a3a73436a248b59b5a64d71fc7585))
- **docx:** Keep the order of header and footer references on save ([5af3699](https://github.com/ChristopherVR/ooxml/commit/5af3699326b80300b537f19f839f2def2932b3cf))
- **docx:** Write only the section properties that changed ([01545a8](https://github.com/ChristopherVR/ooxml/commit/01545a89787cafe9602ba9fb453a181a18e9ca9e))
- **docx:** Declare no namespace again in rebuilt properties ([4a3a4da](https://github.com/ChristopherVR/ooxml/commit/4a3a4da7727d5bf7b2e417eead964abca49e8ca4))
- **xml:** Keep the line break after the declaration of a part ([9af3e23](https://github.com/ChristopherVR/ooxml/commit/9af3e23b3c33368027123f1363c9d1236cc8230e))
- **docx:** Save edited row and cell content controls ([735edbc](https://github.com/ChristopherVR/ooxml/commit/735edbc689a7a6581b22c1527ee04f0f5ca9cf02))
- **docx:** Keep a rebuilt content control's end properties ([dbff2b2](https://github.com/ChristopherVR/ooxml/commit/dbff2b27717f3783c3def6f29ee9b6a8276886b2))
- **docx:** Open a document whose glossary part cannot be read ([bd0aaa5](https://github.com/ChristopherVR/ooxml/commit/bd0aaa564dabfb88570bce7956c9f5da4fa06106))
- **docx:** Save the block controls around a table cell's paragraphs ([a407dd4](https://github.com/ChristopherVR/ooxml/commit/a407dd4fa4ea566ab6a91974b7c62114d5781da5))
- **docx:** Remove a temporary control when a picture in it is replaced ([cb7850e](https://github.com/ChristopherVR/ooxml/commit/cb7850e8644e34fee759aa19ee10de23f6def761))
- **docx:** Keep the caret in a cell whose control content is replaced ([e23bf7a](https://github.com/ChristopherVR/ooxml/commit/e23bf7aabcdd1dd192105df2ae7693a149d8fa52))
- **docx:** Remove a temporary control only when its content changes ([27eeae7](https://github.com/ChristopherVR/ooxml/commit/27eeae75903c975593f9f1f223cc7bd01be2b3f2))
- **docx:** Keep locked controls in a cell whose content is replaced ([45eee25](https://github.com/ChristopherVR/ooxml/commit/45eee25de9efa9b78d4507cf4a9d480e33f68e53))
- **docx:** Delete a selection that runs past a control in full ([ed3a6b7](https://github.com/ChristopherVR/ooxml/commit/ed3a6b7c881fc266b1321d7524d73b7a5686e987))
- **docx:** Type over an inline placeholder at its edge in a control ([4cc63eb](https://github.com/ChristopherVR/ooxml/commit/4cc63eb0dc025e1d0529d672943117331f60938c))
- **docx:** Give a pasted content control a new id ([c55cbe9](https://github.com/ChristopherVR/ooxml/commit/c55cbe996102c380e38ad2bb0ff1d77655f3d8a9))
- **docx:** Unwrap a control the model takes off all its rows or cells ([044a57c](https://github.com/ChristopherVR/ooxml/commit/044a57c4c37c8b3be4bd852ce955ef405631f9b2))
- **docx:** Keep the range markers beside a control when unwrapping it ([766c2ce](https://github.com/ChristopherVR/ooxml/commit/766c2cee1493198309c23260649483f59869d323))
- **docx:** Remove a temporary row control once its row is edited ([424008a](https://github.com/ChristopherVR/ooxml/commit/424008a96e539aafc8a52303ac2cfc2d5d0e01d0))
- **docx:** Tell apart temporary controls that share an id ([5683c6c](https://github.com/ChristopherVR/ooxml/commit/5683c6ce220a61c4be0ecfea9cf3b243a0dc50ea))
- **docx:** Renumber only pasted copies of controls, rows included ([17ca20f](https://github.com/ChristopherVR/ooxml/commit/17ca20f939b7c713385ad71a7475135e65d911ec))
- **docx:** Keep new content control ids within 32-bit integers ([6872925](https://github.com/ChristopherVR/ooxml/commit/687292504309523d7fe42b894280d855724636d2))
- **docx:** Remove a nested block control with a cell's replaced content ([f7b4640](https://github.com/ChristopherVR/ooxml/commit/f7b4640545107f987618676a3fee7241c4defd4f))
- **docx:** Remove a temporary control edited between its parts ([9d42d7f](https://github.com/ChristopherVR/ooxml/commit/9d42d7fe003bac124b46c49933a6ece37ced1e62))
- **docx:** Type over a cell placeholder only within its cell ([983a421](https://github.com/ChristopherVR/ooxml/commit/983a4212394db5b1b7c951ce38016b922d1c77f2))
- **docx:** Keep a deleted temporary control out of the text typed next ([7e2c1dc](https://github.com/ChristopherVR/ooxml/commit/7e2c1dc12850fc7fdefa954d17b63eca6b12d30d))
- **docx:** Write a new control's verbatim properties only as properties ([a5db4d4](https://github.com/ChristopherVR/ooxml/commit/a5db4d452204fe08f993e69e4fb4104bdd4aeea6))
- **docx:** Take a temporary control off only itself when ids repeat ([7cc7c34](https://github.com/ChristopherVR/ooxml/commit/7cc7c346bbfada55667285a52adf9c0f6159e259))
- **docx:** Keep a new control's id clear of the ids of row controls ([459fe27](https://github.com/ChristopherVR/ooxml/commit/459fe273f82b96cf9bea0ee2a4e07640fb69eff4))
- **docx:** Remove a temporary block control that holds a table ([5270cfa](https://github.com/ChristopherVR/ooxml/commit/5270cfa67fb8b0935588e92e22ba8b298c7549c3))
- **docx:** Keep stored formatting through a temporary control's removal ([39b20ea](https://github.com/ChristopherVR/ooxml/commit/39b20ea1236408485184005e5a4bd941d902cef7))
- **docx:** Give a row or cell another control in a w:sdt of its own ([18f11b6](https://github.com/ChristopherVR/ooxml/commit/18f11b6594f9d63b9bbc0a03e3d5f7769b774a77))
- **docx:** Write only valid content control properties ([9003efd](https://github.com/ChristopherVR/ooxml/commit/9003efd9d2391b91d5d52b9892d171d25e539fbc))
- **docx:** Take a content control from pasted HTML only when it is one ([72e8a53](https://github.com/ChristopherVR/ooxml/commit/72e8a5310895e2ea5022921ec768b7c718adc6fa))
- **docx:** Keep a control in one with locked content from changing ([a40013a](https://github.com/ChristopherVR/ooxml/commit/a40013a60f84c1829c3b6a35787aa7e97f41d25e))
- **docx:** Check pasted cell, row and block controls like inline ones ([5556931](https://github.com/ChristopherVR/ooxml/commit/5556931fcfc309ab3811e21e23468fa1b01d823d))
- **docx:** Let a node whose control may not be deleted take attributes ([2f70b3f](https://github.com/ChristopherVR/ooxml/commit/2f70b3f3858322eb4d4ea033fdc61908dd632280))
- **docx:** Apply the lock of a control around a table to the table ([953dbf5](https://github.com/ChristopherVR/ooxml/commit/953dbf5a4d191b443ee6ba756723503e69e252d9))
- **docx:** Keep locked row and table controls when replacing a cell ([6d5aeae](https://github.com/ChristopherVR/ooxml/commit/6d5aeaed5f9c88327476bf6c6635cebeb257a23d))
- **docx:** Leave range markers out of what a row or cell control holds ([6107aba](https://github.com/ChristopherVR/ooxml/commit/6107aba69ad28ef2d4444f506a9d139ae0e92224))
- **docx:** Join cells given one control whose id Word cannot read ([18b7511](https://github.com/ChristopherVR/ooxml/commit/18b7511490543d08e406cd9b7673d1567f6f07ad))
- **docx:** Keep a control whose picked entry shows no text ([1571fa0](https://github.com/ChristopherVR/ooxml/commit/1571fa0646868f5ad83bbe4498153c3c69e092c3))
- **docx:** Undo commands on a control that may not be deleted ([53cd8dd](https://github.com/ChristopherVR/ooxml/commit/53cd8dd924cdc2cd9af6306c581dbdcff079d3fd))
- **docx:** Apply a cell control's rules to a paste ([4a59e85](https://github.com/ChristopherVR/ooxml/commit/4a59e85b592c21601e57b9ee28e537fd1b108245))
- **docx:** Keep the properties of a control written anew as another kind ([98d121d](https://github.com/ChristopherVR/ooxml/commit/98d121d17b0b4649cced59f795a7f55bae538151))
- **docx:** Take and write only values of a control's own kinds ([cd0d434](https://github.com/ChristopherVR/ooxml/commit/cd0d434b0c03f4b691dd412d2ac9fdaf6faddbe1))
- **docx:** Let undo and redo take back a pasted locked control ([d768209](https://github.com/ChristopherVR/ooxml/commit/d76820901174729d6ec4f6422f42c250338532a4))
- **docx:** Take no pasted control nested deeper than a control is ([0578920](https://github.com/ChristopherVR/ooxml/commit/057892030a4a39478d50cba97fa1f528bb5857d9))
- **docx:** Edit paragraphs that hold proofing marks, symbols and smart tags ([8d2b489](https://github.com/ChristopherVR/ooxml/commit/8d2b48976c96322b0be46a5ee1a716d8f500fcb3))
- **docx:** Read smart tags and custom XML inside simple fields ([91a8d5b](https://github.com/ChristopherVR/ooxml/commit/91a8d5b9c93ee68442ba24b5506dfa8add0aa28a))
- **docx:** Keep markers and smart tags in place in a rebuilt paragraph ([8ddce70](https://github.com/ChristopherVR/ooxml/commit/8ddce70d17ba25ff6a1887f91c907ecba70a9b1f))
- **docx:** Draw symbols that share their run with text in their font ([c824a19](https://github.com/ChristopherVR/ooxml/commit/c824a1962c53d692c2e72c818b911e88c56da561))
- **docx:** Read a w:sym code that is half a surrogate pair as no symbol ([f76c279](https://github.com/ChristopherVR/ooxml/commit/f76c27920bf1307a013805d47380e310ce91ff2c))
- **docx:** Lay out positional tabs at their alignment point ([00c188d](https://github.com/ChristopherVR/ooxml/commit/00c188d671ecf61bb65fee3fd4f778ac1387d213))
- **docx:** Honour content control locks around legacy form fields ([1a7e72f](https://github.com/ChristopherVR/ooxml/commit/1a7e72fd20b89022fc197ecce7cd4eab07c99ba2))
- **docx:** Fill form fields whose data is indented in the begin marker ([17081e8](https://github.com/ChristopherVR/ooxml/commit/17081e88f81f35becbeb09346d2bf4340306eb28))
- **docx:** Place section breaks after block content controls ([7669156](https://github.com/ChristopherVR/ooxml/commit/76691569dda561c03fdb2eb62b6eb51b32054e71))
- **docx:** Keep headers, footers and notes read-only under forms protection ([4be8e69](https://github.com/ChristopherVR/ooxml/commit/4be8e69364180135598db377a0e781fe7182909c))
- **docx:** Let attributes change in the editable parts of a protected form ([8758cc9](https://github.com/ChristopherVR/ooxml/commit/8758cc9c8655bc8ea0c97c32e01b603d3650f2a5))
- **docx:** Place unprotected sections of a protected form as layout does ([23e746c](https://github.com/ChristopherVR/ooxml/commit/23e746c857a46baf3ac2a11f9a610900c2a9212a))
- **docx:** Let the editor renumber split paragraphs in a protected form ([3e338e5](https://github.com/ChristopherVR/ooxml/commit/3e338e5017a620acad9b0b011e09c5ec91f5dcd3))
- **docx:** Keep disabled text fields read-only inside content controls ([91f250e](https://github.com/ChristopherVR/ooxml/commit/91f250e0d33c65afe45aa9567c021f6fba44e9bb))
- **docx:** Operate form check boxes and drop-downs from the keyboard ([b0eb45d](https://github.com/ChristopherVR/ooxml/commit/b0eb45dd8f780b0dd82b3d11fc2e5a309c7d6ff9))
- **docx:** Keep markers inside the tracked change they were read in ([ca4f3c9](https://github.com/ChristopherVR/ooxml/commit/ca4f3c98e371862efa5bd76ccf278d41d90058a6))
- **text:** Keep unchanged words between far-apart edits in a diff ([3cf0b04](https://github.com/ChristopherVR/ooxml/commit/3cf0b0495a5c3c2d339b22c5db2b547c14921fbd))
- **docx:** Align positional tabs to the closer of indent and margin ([3b8e024](https://github.com/ChristopherVR/ooxml/commit/3b8e024798d923607ea5bef4e6e644c77589ec2e))
- **docx:** Treat neighbouring unprotected sections as one range ([85793e5](https://github.com/ChristopherVR/ooxml/commit/85793e5b39a7369c5e24ef03e34714e3876f8723))
- **docx:** Keep section ends in place when the editor renumbers blocks ([bc1e71d](https://github.com/ChristopherVR/ooxml/commit/bc1e71da10da3c89b3ca9dd9225ff256fa204393))
- **docx:** Keep an empty range in order inside a tracked change ([1d2535a](https://github.com/ChristopherVR/ooxml/commit/1d2535a03dc3e3245b122591ce8fb74a6b388a42))
- **docx:** Keep a disabled field's formatting in a protected form ([c14cad8](https://github.com/ChristopherVR/ooxml/commit/c14cad8770fceb74ed3bfb3a181fb46169c2e655))
- **docx:** Keep markers at their characters in merged tracked runs ([ddab61b](https://github.com/ChristopherVR/ooxml/commit/ddab61b8e7da6bddb6e5048fd4fccdbe0a986dfd))
- **docx:** Keep a hyperlink's markup when its whole label is replaced ([57e059d](https://github.com/ChristopherVR/ooxml/commit/57e059d7b3fb4b3515277c81c0a83b4388dc4bc8))
- **docx:** Replace a blank text field's en spaces with typed text ([4e15c92](https://github.com/ChristopherVR/ooxml/commit/4e15c92e18d738550bf23f1db0060098553e1493))
- **docx:** Change run boundaries over identical unmodeled properties ([38c2ad8](https://github.com/ChristopherVR/ooxml/commit/38c2ad8e45f833c800f430c9b6ac5e58cd25ab1a))
- **docx:** Keep symbols apart from text with the same character ([dda1b99](https://github.com/ChristopherVR/ooxml/commit/dda1b99c8d4adefabd97e12cd1ba737e88be596b))
- **docx:** Keep sections in place when a field splits a paragraph ([c8ef570](https://github.com/ChristopherVR/ooxml/commit/c8ef5702f6504ee134721c11d50e7c67a6aef856))
- **docx:** Enforce document protection that leaves enforcement unsaid ([b5c6adb](https://github.com/ChristopherVR/ooxml/commit/b5c6adb018c4b3913d4cb850f181c2e4e32bf131))
- **docx:** Undo an edit to a text field past its maximum length ([9eee5fb](https://github.com/ChristopherVR/ooxml/commit/9eee5fb720ec5618823e22857cb95b092b618667))
- **docx:** Keep a form field's bookmark around it when the field moves ([42dcb86](https://github.com/ChristopherVR/ooxml/commit/42dcb86ba0f9a2668c22f8463cc02ab4272df847))
- **docx:** Keep a pasted tab ordinary beside a positional tab ([e31ea3a](https://github.com/ChristopherVR/ooxml/commit/e31ea3a1f8fef35058c6dd239bac8a88f0555cb7))
- **docx:** Keep a protected form's fields from taking formatting ([e137fb6](https://github.com/ChristopherVR/ooxml/commit/e137fb69fbfee30f6e7661d34208deeb85078cfb))
- **docx:** Follow a form field's bookmark that opens after its begin ([47f8b2b](https://github.com/ChristopherVR/ooxml/commit/47f8b2b5ab7435d590e07adcb2786feab5c928bd))
- **docx:** Count an empty paragraph in the style as a STYLEREF match ([dd05b86](https://github.com/ChristopherVR/ooxml/commit/dd05b86a22c395c71bb47b8a604b285585b2d261))
- **docx:** Read tables nested in a cell in reading order for STYLEREF ([1af2735](https://github.com/ChristopherVR/ooxml/commit/1af27351529c85a62331370fd8854c9a40900dca))
- **docx:** Keep a STYLEREF \t result when words stand between levels ([f26b216](https://github.com/ChristopherVR/ooxml/commit/f26b216a42906aa7d3e7de533d381af019e34bb2))
- **docx:** Update STYLEREF fields in tables nested in a cell ([651fd55](https://github.com/ChristopherVR/ooxml/commit/651fd55087642abef402035826061ad56e94a81b))
- **docx:** Keep the typed error of an invalid model with STYLEREF fields ([3480b3a](https://github.com/ChristopherVR/ooxml/commit/3480b3aa3b8d37f9ea0e4dcf18c8e7062124468b))
- **docx:** Number an unnumbered STYLEREF match 0, as Word does ([a0eb495](https://github.com/ChristopherVR/ooxml/commit/a0eb495adecbdb740a0273dfb176bb736a7c09b4))
- **docx:** Format a CHARFORMAT STYLEREF result like its field name ([8030a2f](https://github.com/ChristopherVR/ooxml/commit/8030a2f04c5e10aa1c9d37ffae987d1796d676fb))
- **docx:** Count a paragraph box without lines as shown on its page ([3b91863](https://github.com/ChristopherVR/ooxml/commit/3b918630519025cbdf75a136fb672e94eb1bdfc2))
- **docx:** Find STYLEREF text around a page by the pages that show it ([3fbe54c](https://github.com/ChristopherVR/ooxml/commit/3fbe54cbf9adcdd5e25573db54d45e3315c8be39))
- **docx:** Clear a body STYLEREF result in Update Fields ([b173820](https://github.com/ChristopherVR/ooxml/commit/b1738206c0606a95963611fad547d8eb466560c8))
- **docx:** Reformat a CHARFORMAT STYLEREF result whose text is current ([c5687d5](https://github.com/ChristopherVR/ooxml/commit/c5687d5bcc7afdae91d3f1f721e2b22cfa08ef98))
- **docx:** Number list paragraphs in tables nested in a cell ([c96f229](https://github.com/ChristopherVR/ooxml/commit/c96f2293d12eafd1b11e23e48eebd6b4d7330959))
- **docx:** Refresh STYLEREF results on save part by part ([1043f94](https://github.com/ChristopherVR/ooxml/commit/1043f9408b9cf0c775aef311463cce6047e74133))
- **docx:** Keep field results out of text a revision deletes ([c6b59e4](https://github.com/ChristopherVR/ooxml/commit/c6b59e4d16aa87f65e1ea7b5716d162e01e5143d))
- **docx:** Treat text hidden through its style as hidden in STYLEREF ([af198c2](https://github.com/ChristopherVR/ooxml/commit/af198c21d842676b68ceacbd7352a1394a9a0c27))
- **docx:** Read a STYLEREF style that comes after its switches ([ba5191a](https://github.com/ChristopherVR/ooxml/commit/ba5191a1d761c46b58fb7d186f36992883a67377))
- **docx:** Leave a paragraph a tracked change deletes out of STYLEREF ([c1bcfe6](https://github.com/ChristopherVR/ooxml/commit/c1bcfe6125ba351ad4beb1defcb06e626037be0b))
- **docx:** Give a STYLEREF \n in a numbered paragraph its own number ([3dae245](https://github.com/ChristopherVR/ooxml/commit/3dae24520f018db7ab664978e08e794254868141))
- **pptx:** Render weight-named font families at their weight ([7188288](https://github.com/ChristopherVR/ooxml/commit/718828829585145b461742c04e030fe3fbbd2d52))
- **color:** Require each palette variant to name its step ([70d7d9a](https://github.com/ChristopherVR/ooxml/commit/70d7d9a949e9dc5289bacf33bf63bd9af4c9f258))
- **docx:** Import verbatim control properties through importElement ([6f02c7e](https://github.com/ChristopherVR/ooxml/commit/6f02c7e8d4be2d7787ff1566de336f9fe1b95a5f))
- **color:** Require each palette variant to name its step ([3135862](https://github.com/ChristopherVR/ooxml/commit/3135862978fd352498d977335777555ba519428a))
- **docx:** Drop a label's trailing colon without a pattern ([8860b15](https://github.com/ChristopherVR/ooxml/commit/8860b15ee32640dc75305dc8cd175fb83c3fe883))
- **docx:** Leave text hidden through its style out of form labels ([2b9c5a2](https://github.com/ChristopherVR/ooxml/commit/2b9c5a2ed1dd8db6bb1a2ee35585c2f42d86a850))
- **docx:** Write a new content control's properties only when valid ([3a8e23a](https://github.com/ChristopherVR/ooxml/commit/3a8e23ac2df41db82357568749240592eab361a5))
- **docx:** Keep foreign verbatim properties out of pasted controls ([9ee6664](https://github.com/ChristopherVR/ooxml/commit/9ee666419ca8fdcf4bea3a3f58753011057a798f))
- **docx:** Keep a copied control's binding and check extension types ([19e6e78](https://github.com/ChristopherVR/ooxml/commit/19e6e785a34c94e0e8bf86e92dc4def22e0972fc))
- **docx:** Take and write only values of a control's own kinds ([cb4b8e1](https://github.com/ChristopherVR/ooxml/commit/cb4b8e148a3666da6abf9175cc3760699a38a4a0))
- **pptx:** Render flowChart connector presets as shapes, not lines ([08399ae](https://github.com/ChristopherVR/ooxml/commit/08399aea49db3270d6ef9c9c163c0ea3b6f8e23f))
- **pptx:** Paint picture fills inherited from layout placeholders ([70bf7f9](https://github.com/ChristopherVR/ooxml/commit/70bf7f91beda9ae8e4d70472134222afc873dc68))

### Performance

- **xlsx:** Copy cells cheaply in undo records ([434c330](https://github.com/ChristopherVR/ooxml/commit/434c330152e9be61cd575b63754b34229c223f6d))
- **xlsx:** List and recalculate a bulk write's cells per block ([e14aab9](https://github.com/ChristopherVR/ooxml/commit/e14aab97cdb409669194064eb7abb77cc312c4fc))
- **xlsx:** Copy each format once when copying a block ([cbd9a10](https://github.com/ChristopherVR/ooxml/commit/cbd9a104732e0140d10c8b0dc18c408d3dd602cd))
- **xlsx:** Look up changed cells only for formulas that may spill ([611e237](https://github.com/ChristopherVR/ooxml/commit/611e2376e4d074c03e01a9a2730c84d0282ac6c2))
- **xlsx:** Clear a sparse stored spill by its stored cells ([a1f04d5](https://github.com/ChristopherVR/ooxml/commit/a1f04d588169a00417db55091a6efc40e5c0c45b))
- **docx:** Rescan only the edited text for symbol fonts ([9041c6b](https://github.com/ChristopherVR/ooxml/commit/9041c6b72564d43ebd11e631995f7c877b36757d))

### Refactor

- **docx:** Move the section property writer into its own module ([7450804](https://github.com/ChristopherVR/ooxml/commit/74508048f93e37beba499868a1fbdc00bbf11c24))

### Documentation

- **xlsx:** Describe csv typing as an approximation of excel ([8b38142](https://github.com/ChristopherVR/ooxml/commit/8b381425d33ee98a11ca8b1e8ea9d5ba91845503))
- **xlsx:** Document workbook comparison ([92db6c7](https://github.com/ChristopherVR/ooxml/commit/92db6c7439988394da7ad1aa1128a06e92c7e1ad))

### Testing

- **xlsx:** Pin the cached range end for a date-time maximum ([7e126ce](https://github.com/ChristopherVR/ooxml/commit/7e126ce9c177a4e6fffccaab818f7f392a7397fa))
- **xlsx:** Make the element limit test reach the full parser again ([8a42ee8](https://github.com/ChristopherVR/ooxml/commit/8a42ee8b47ab45aabc983e0de35ef7aac41fe40b))
- **docx:** Pin STYLEREF heading levels to the built-in heading names ([e42cd63](https://github.com/ChristopherVR/ooxml/commit/e42cd63930beaf3c032ae5c978512e0af765b448))

## [1.20.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.20.0) - 2026-10-21

### Features

- **xlsx:** Expose composable spreadsheet building blocks ([9aef499](https://github.com/ChristopherVR/ooxml/commit/9aef499f76196be6dd008ae873ac8f0d4caeeb58))
- **visio:** Expose canvas building blocks and host permissions ([e464a1c](https://github.com/ChristopherVR/ooxml/commit/e464a1c0399434430925e0e59b430b5788f5d8d9))
- **xlsx:** Expand workbook inspection and cell reads ([#117](https://github.com/ChristopherVR/ooxml/issues/117)) ([481bcc2](https://github.com/ChristopherVR/ooxml/commit/481bcc265611822a628c121f00897ec6b3e95cd6))
- **pptx:** Add layout-inheriting text placeholders ([#113](https://github.com/ChristopherVR/ooxml/issues/113)) ([a9bb079](https://github.com/ChristopherVR/ooxml/commit/a9bb07957fcf9aa1a12406911726211b415c690a))

### Bug Fixes

- **ui:** Harden composition lifecycle and consumer checks ([6aa52be](https://github.com/ChristopherVR/ooxml/commit/6aa52be88175ca4f46f6f3b1c223ef06a8f1f915))

### Performance

- **xlsx:** Record only changed row and column dimensions ([#115](https://github.com/ChristopherVR/ooxml/issues/115)) ([143cfd5](https://github.com/ChristopherVR/ooxml/commit/143cfd51c4a63aec19aae6df41993b6127378663))
- **xlsx:** Keep comments and cdata on the XML fast path ([#119](https://github.com/ChristopherVR/ooxml/issues/119)) ([ee7212a](https://github.com/ChristopherVR/ooxml/commit/ee7212afc204e15b5977d215f5cc61c99aaf4bc3))

### Dependencies

- **deps:** Update dev tools and fix svelte type checks ([#107](https://github.com/ChristopherVR/ooxml/issues/107)) ([550eac2](https://github.com/ChristopherVR/ooxml/commit/550eac24d469d14245a0ac71789e01c8d5fb50f9))

### Chores

- Integrate latest main before full verification ([3bec814](https://github.com/ChristopherVR/ooxml/commit/3bec814857ae675f31eba14fcec59a3db4e1cb77))

## [1.19.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.19.2) - 2026-10-20

### Bug Fixes

- **docx:** Preserve text edits in irregular table rows ([#111](https://github.com/ChristopherVR/ooxml/issues/111)) ([fd234d7](https://github.com/ChristopherVR/ooxml/commit/fd234d7484f52a0a564a7e5e71306b5f811064b2))

### Performance

- **xlsx:** Avoid repeated grid scans when fitting rows ([#112](https://github.com/ChristopherVR/ooxml/issues/112)) ([2dc34f7](https://github.com/ChristopherVR/ooxml/commit/2dc34f77d65deedb5ad13efe5f051ea7f1805808))

### Dependencies

- **deps:** Update emf-converter to 4.21.0 ([#106](https://github.com/ChristopherVR/ooxml/issues/106)) ([641ae31](https://github.com/ChristopherVR/ooxml/commit/641ae316b7de07ed6f3c5158e8b154c991e1b719))

## [1.19.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.19.1) - 2026-10-20

### Bug Fixes

- **deps:** Adapt error codes and iframe tests to updated dependencies ([550070e](https://github.com/ChristopherVR/ooxml/commit/550070e59951c339a67c7e3d6920b9b7ac0c1004))
- **pptx:** Link authors when saving first-time comments ([6b6ea0d](https://github.com/ChristopherVR/ooxml/commit/6b6ea0d149f8073ddf10d44454795e54386e5ec3))

### Dependencies

- **deps:** Merge dependency update ([#92](https://github.com/ChristopherVR/ooxml/issues/92)) ([ce1b012](https://github.com/ChristopherVR/ooxml/commit/ce1b01215261b162443f903e1a2086ed4110ae28))
- **deps:** Bump the production-minor-and-patch group with 22 updates ([02d7713](https://github.com/ChristopherVR/ooxml/commit/02d7713ceb301921fd6c7706138d64f4c10a9d38))
- **deps:** Merge dependency update ([#94](https://github.com/ChristopherVR/ooxml/issues/94)) ([e381aba](https://github.com/ChristopherVR/ooxml/commit/e381abaa11794233cdea85a9dc6d098d4cb338c4))
- **deps:** Merge dependency update ([#95](https://github.com/ChristopherVR/ooxml/issues/95)) ([0926eac](https://github.com/ChristopherVR/ooxml/commit/0926eac231cb49749433fb7a9eac870cc7996e52))
- **deps:** Merge dependency update ([#96](https://github.com/ChristopherVR/ooxml/issues/96)) ([33b0ebb](https://github.com/ChristopherVR/ooxml/commit/33b0ebb6a16b4448d577c169c79187466d4148a3))

### Chores

- **deps-dev:** Bump @types/node ([df60cd7](https://github.com/ChristopherVR/ooxml/commit/df60cd7aff4efb7006ac0a6cfd1c69b08230a011))
- **deps-dev:** Bump tsup from 8.5.1 to 9.0.0 ([9835e80](https://github.com/ChristopherVR/ooxml/commit/9835e8038a9a271e37e286e524496513910553a6))
- **deps-dev:** Bump the development-minor-and-patch group with 14 updates ([1cdc60b](https://github.com/ChristopherVR/ooxml/commit/1cdc60b0f0a591304a2240ffcb550eccfd8d2487))
- **pptx:** Integrate current main with dependency updates ([713239b](https://github.com/ChristopherVR/ooxml/commit/713239b3b9166d0010dcd058ea758c11ff2425c0))

## [1.19.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.19.0) - 2026-10-17

### Features

- **chart:** Honor native markers throughout shared rendering ([a7aeee1](https://github.com/ChristopherVR/ooxml/commit/a7aeee171248fc565b7bc9d611e054b659954243))

### Bug Fixes

- **chart:** Apply shared axis scaling to radar charts ([4acbf15](https://github.com/ChristopherVR/ooxml/commit/4acbf1556d8ac89371f736a8b7b5f7a5aedc3609))

### Refactor

- **chart:** Share axis ranges and native gridline rendering ([8c26687](https://github.com/ChristopherVR/ooxml/commit/8c26687a7b3196955df602198528adc83fce259b))
- **chart:** Share pptx marker geometry with neutral rendering ([b246d63](https://github.com/ChristopherVR/ooxml/commit/b246d6315c32412298508d9b2a944b0c9bafc26b))

## [1.18.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.18.0) - 2026-10-17

### Features

- **xlsx:** Write and read a chart workbook for embedding ([393bb58](https://github.com/ChristopherVR/ooxml/commit/393bb58720f7f268f43fb5c42331b8cd9a46f893))
- **visio:** Embed an Excel chart as an object, as Insert > Chart does ([e1f7db3](https://github.com/ChristopherVR/ooxml/commit/e1f7db3de67b3afe5aa76d6c980c5ce59e3476b1))
- **visio:** Place a new chart object on the page ([c3a8a01](https://github.com/ChristopherVR/ooxml/commit/c3a8a0115b2db7366c0ff570bd0b2a67ae89f8a4))
- **chart:** Draw data labels in the shared chart renderer ([32142ef](https://github.com/ChristopherVR/ooxml/commit/32142ef32c392548fdf5f79aa9d7f659356fac70))

### Bug Fixes

- **chart:** Preserve data label inheritance and source formats ([e92e5eb](https://github.com/ChristopherVR/ooxml/commit/e92e5eb80b098f6331fa21a5dc284018d56ec686))

### Documentation

- **chart:** Gap report and harness for the shared chart renderer ([b166877](https://github.com/ChristopherVR/ooxml/commit/b1668770e66e241704dd5ec9a04d2813e522acc4))

## [1.17.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.17.0) - 2026-10-17

### Features

- **ui:** Honour undo levels and ScreenTip style in visio options ([1ce62d3](https://github.com/ChristopherVR/ooxml/commit/1ce62d39fe7c7101f91ce93d4a34e612830946be))
- **xlsx:** Draw a chart from typed grid data ([ff985b6](https://github.com/ChristopherVR/ooxml/commit/ff985b69c0018da39896e21504132d07bf8fdf5b))

### Bug Fixes

- **xml:** Close the remaining code scanning alerts ([6d85151](https://github.com/ChristopherVR/ooxml/commit/6d85151b85dc65fe03c26079c8e76e162dffd5c5))
- **xlsx:** Look sheets up with at so no key reaches a prototype ([41a0b04](https://github.com/ChristopherVR/ooxml/commit/41a0b04fd2dde8a6f5ece20ac46b595c3a130108))

## [1.16.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.16.1) - 2026-10-16

### Bug Fixes

- **xml:** Close code scanning alerts and steady the docx presence spec ([442b249](https://github.com/ChristopherVR/ooxml/commit/442b249cce1de4fdd228d073b394d741733f4c08))

## [1.16.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.16.0) - 2026-10-16

### Features

- **xlsx:** Values on rows under a PivotTable report filter ([cd095b0](https://github.com/ChristopherVR/ooxml/commit/cd095b0dd28a46e9e16c8f8a3bf46d47c7a8b9b8))
- **xlsx:** Reproduce PivotTable captions in the language of the file ([be4c874](https://github.com/ChristopherVR/ooxml/commit/be4c874a79b30be170a69ef0b68efa356b74a79a))
- **pptx:** Apply theme effect schemes and background styles ([998bb4b](https://github.com/ChristopherVR/ooxml/commit/998bb4b52c0d3606d0d4c26a0f26c970b4684b69))
- **pptx:** Resolve a style against another effect scheme ([6db6a07](https://github.com/ChristopherVR/ooxml/commit/6db6a0777b8a82a787f8a78015b34513df4c2f0a))
- **pptx:** Expose a package's real theme variants on the handler ([f176c1b](https://github.com/ChristopherVR/ooxml/commit/f176c1bcd2974005606fcc3588a5d3620de414b8))
- **pptx:** Save chart picture, pattern, gradient, 3-D and text formats ([979e444](https://github.com/ChristopherVR/ooxml/commit/979e444af1cab982a8e1ea2360325646efeec6d4))

### Bug Fixes

- **pptx:** Write ChartEx bin size and count as val attributes ([457df13](https://github.com/ChristopherVR/ooxml/commit/457df13ae1c4bafbb61d53b41a3078e7a74556b4))
- **pptx:** Write animation graphicEl children in the DrawingML namespace ([9b7604d](https://github.com/ChristopherVR/ooxml/commit/9b7604d417495e0c89342207ffb2ed4afc5906ab))
- **pptx:** Mirror chart text colour edits and keep automatic label angles ([c8f12c3](https://github.com/ChristopherVR/ooxml/commit/c8f12c3b17c0fc778fc5905a4d8ba8c0f2fd0e2a))
- **pptx:** Keep a chart title's size when its text format is edited ([67b433c](https://github.com/ChristopherVR/ooxml/commit/67b433c3dd77863e37201441c851dc9b1e9b60ec))
- **pptx:** See data labels of a second chart group of the same type ([06e7685](https://github.com/ChristopherVR/ooxml/commit/06e7685fd29fc9c5239c8161aa0963e09378adbc))
- **pptx:** Sync a slide background style over collaboration ([32bc400](https://github.com/ChristopherVR/ooxml/commit/32bc400deccd8a4c53df15aec8e4c1245b392654))
- **pptx:** Center resized slide content in pixel coordinates ([#86](https://github.com/ChristopherVR/ooxml/issues/86)) ([fbbdfee](https://github.com/ChristopherVR/ooxml/commit/fbbdfee9dfe9b718ed02f0847e2a1197661f2f33))
- **pptx:** Preserve picture source crops in svg exports ([#88](https://github.com/ChristopherVR/ooxml/issues/88)) ([97c254c](https://github.com/ChristopherVR/ooxml/commit/97c254c159e7486e77b425be95bbe17aca0955ea))

### Testing

- **pptx:** Make the generated e2e decks open in PowerPoint ([036e0eb](https://github.com/ChristopherVR/ooxml/commit/036e0eb438d8664230afe7fe2de44a1e9365fb9b))

## [1.15.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.15.0) - 2026-10-16

### Features

- **teams:** Probe, check and end sessions from the client ([dab7217](https://github.com/ChristopherVR/ooxml/commit/dab7217734937ba5851796ad89e3a9c25d640d37))
- **teams:** Repeat meetings monthly and yearly ([3eb2406](https://github.com/ChristopherVR/ooxml/commit/3eb2406733a4a19791af8b0196357288d0e7b04e))
- **xlsx:** Custom subtotals on PivotTable column fields ([0b86fd5](https://github.com/ChristopherVR/ooxml/commit/0b86fd53c1743829a003cad9ea1a22d1d9f1eb0e))
- **xlsx:** Values on rows with any number of PivotTable fields ([c227437](https://github.com/ChristopherVR/ooxml/commit/c2274377b777b4ca98bc95a1b7d2d5c6ab97f634))
- **xlsx:** Date groups with report filters, hidden items and timelines ([a072ec6](https://github.com/ChristopherVR/ooxml/commit/a072ec6c8b1e8983686abe15f064eee8ed0741e9))
- **xlsx:** Read date group labels written in another language ([eccf72b](https://github.com/ChristopherVR/ooxml/commit/eccf72bb7ce10e827b0b9a360dbdf60c7489cfb3))
- **geometry:** Add the PowerPoint shape gallery catalogue ([2fb79e2](https://github.com/ChristopherVR/ooxml/commit/2fb79e2717cf9094a2692d04503e95cc09453467))
- **pptx:** Add chart element format and options edit operations ([d99f83e](https://github.com/ChristopherVR/ooxml/commit/d99f83ec63e6251c4aaa39a31ad5d2f4d2659b54))
- **pptx:** Read chart element formats from each element's spPr on load ([46620d0](https://github.com/ChristopherVR/ooxml/commit/46620d08e61513234ba61964e4f751d679fcb28b))

### Testing

- **xlsx:** Accept column subtotals, row values and filtered date groups in Excel ([c8c0f05](https://github.com/ChristopherVR/ooxml/commit/c8c0f053fcaf956a2b2df2d52f2eac17558e53a0))

## [1.14.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.14.0) - 2026-10-15

### Features

- **ui:** Edit headers and footers in place on print layout pages ([9e985ae](https://github.com/ChristopherVR/ooxml/commit/9e985ae1a29ec3a23d9555d2b5e847bf143c3173))
- **chart:** Draw combination, waterfall and histogram charts ([ae79ec2](https://github.com/ChristopherVR/ooxml/commit/ae79ec24da6576a4497fcc4fce0b444be436dcc1))
- **xlsx:** Draw combination, waterfall and histogram charts ([753dea7](https://github.com/ChristopherVR/ooxml/commit/753dea7e9f64cb3641643df907d5faa35612cf11))
- **docx:** Draw combination, waterfall and histogram charts ([93ee797](https://github.com/ChristopherVR/ooxml/commit/93ee797ad2083797d13e28ef8bce6df9bbdc333e))
- **xlsx:** Add page layout and page break preview geometry ([ec99c5d](https://github.com/ChristopherVR/ooxml/commit/ec99c5d1078371b436f5b729bbcf71947f4295b0))
- **xlsx:** Add workbook view commands, icons and strings ([d956e46](https://github.com/ChristopherVR/ooxml/commit/d956e46817dc62d46f21bc471e87cbfda428e9dc))
- **xlsx:** Fill each page view page with the cells that fit ([c76fb60](https://github.com/ChristopherVR/ooxml/commit/c76fb606796a9734956427b5ae33120925583f67))
- **xlsx:** Add goal seek, data tables and scenarios to core ([a9ebe39](https://github.com/ChristopherVR/ooxml/commit/a9ebe39efc70d330b1ca34adfcc2b18568d9fff2))
- **xlsx:** Add what-if commands, strings and data table formula text ([532dedc](https://github.com/ChristopherVR/ooxml/commit/532dedc25aaa80df06ba75e77f90db0bd1d4acd6))
- **teams:** Add @mentions with a people picker in the composer ([2bb877a](https://github.com/ChristopherVR/ooxml/commit/2bb877a050dae027eb948e6d52b9b068934d927e))
- **teams:** Add an Activity feed derived from the shared chat data ([6f53e8a](https://github.com/ChristopherVR/ooxml/commit/6f53e8ac925ba74f7f4a4b1dec37c5b6849797ff))
- **teams:** Announce new activity with toasts, desktop notifications and sound ([fe29b00](https://github.com/ChristopherVR/ooxml/commit/fe29b006d4830489b19c097290b132a5581ddb98))
- **visio:** Read stencils and drop their masters into a drawing ([2920f00](https://github.com/ChristopherVR/ooxml/commit/2920f00549b4831486b85d6a91b2726de9daf83d))
- **ui:** Open stencil files and collect My Shapes in the visio pane ([fe6312f](https://github.com/ChristopherVR/ooxml/commit/fe6312fa2da5e0dab162acacfc28b3b91fb80bc2))
- **visio:** Reroute right-angle connectors around a shape moved onto them ([fb19bef](https://github.com/ChristopherVR/ooxml/commit/fb19befbba9c2483a6627f33c730ccbc6cfcc658))
- **visio:** Recalculate formulas that use rounding, power and log ([b2bc840](https://github.com/ChristopherVR/ooxml/commit/b2bc8408557c6b997fe8315c822929a334233b62))
- **teams:** Add private chats, meetings and a calendar to the client ([a6c2748](https://github.com/ChristopherVR/ooxml/commit/a6c2748426473192a2e16d37d3856f8accc27673))
- **chart:** Draw bubble, stock, treemap and sunburst charts ([94a4240](https://github.com/ChristopherVR/ooxml/commit/94a424016e799722b22205f87b17e68fd5d5f816))
- **xlsx:** Draw bubble, stock, treemap and sunburst charts from live cells ([11a4b36](https://github.com/ChristopherVR/ooxml/commit/11a4b367b7e116590c60d8eaccbf051563ae5c97))
- **docx:** Draw bubble, stock, treemap and sunburst charts ([7053196](https://github.com/ChristopherVR/ooxml/commit/7053196003aeb7ad83dcb546ffef0a179c4331c5))
- **chart:** Honour stock bar formatting, draw volume stock, pad bubble axes ([614fc42](https://github.com/ChristopherVR/ooxml/commit/614fc421668e707be211c37658ea76681174eed5))
- **ui:** Edit nested table cells on print layout pages ([8b2662b](https://github.com/ChristopherVR/ooxml/commit/8b2662b9dc87322311a02d7ec6e9b97164da6280))
- **docx:** Write moved floating pictures and report their frame origin ([e272dc4](https://github.com/ChristopherVR/ooxml/commit/e272dc42157b758b96bf4c425681fdb9597d9c89))
- **docx:** Paginate plain documents incrementally after an edit ([7521712](https://github.com/ChristopherVR/ooxml/commit/7521712eba07913ff90a9205d982cd7a434a95b9))
- **xlsx:** Read, filter and write table and pivot slicers ([9cb2c26](https://github.com/ChristopherVR/ooxml/commit/9cb2c26b7d8226707b0d299d313e145dd2934d5b))
- **xlsx:** Add slicer commands, helpers and strings ([bf7db7f](https://github.com/ChristopherVR/ooxml/commit/bf7db7f08d54279540d942230c15cec98f4f2193))
- **xlsx:** Read, filter and write PivotTable timelines ([e4282ec](https://github.com/ChristopherVR/ooxml/commit/e4282ec69e15ffbecdab8ce7371df2cffa801128))
- **ui:** Draw timelines and add Insert > Timeline with a Timeline tab ([c525b8c](https://github.com/ChristopherVR/ooxml/commit/c525b8c83558ba8c23ec0e2c772cae57bd4e26d8))
- **xlsx:** Group PivotTable fields by number ranges ([9a9014f](https://github.com/ChristopherVR/ooxml/commit/9a9014f0728979e09843d7781130e09b45cecfac))
- **docx:** Read, edit and write content controls ([42a22a3](https://github.com/ChristopherVR/ooxml/commit/42a22a3d6bdb0babf6eb82792173958d179cfeb4))
- **docx:** Edit and insert content controls in the editor ([b1f3fce](https://github.com/ChristopherVR/ooxml/commit/b1f3fce94392d32919e1bd716c1cc5c0b7bf8911))
- **math:** Draw equations as SVG and write them to Office Math ([cf5d2c0](https://github.com/ChristopherVR/ooxml/commit/cf5d2c09691aea6434a35a23d8116d888a79f320))
- **ui:** Insert and edit equations from LaTeX in the Word editor ([88b8964](https://github.com/ChristopherVR/ooxml/commit/88b8964bc1ff1509f37889f835dad75762f57268))
- **docx:** Read, draw and write drawing shapes ([7c39452](https://github.com/ChristopherVR/ooxml/commit/7c3945284384cf263c4a3c21f2b31bce57a43d82))
- **ui:** Draw and format shapes from Insert > Shapes ([b63e03c](https://github.com/ChristopherVR/ooxml/commit/b63e03c93b3dca7e9bb37946b9a841f7b779358c))
- **automation:** Build word, excel and powerpoint files from outlines ([eda7e9e](https://github.com/ChristopherVR/ooxml/commit/eda7e9e7e5739764d2de03f93a71dcb7a268a78a))
- **teams:** Share assistant chats over the collaboration engine ([439b0ce](https://github.com/ChristopherVR/ooxml/commit/439b0ce5010fb4722b955c3385eb087bf76301b1))
- **automation:** Suggest word edits as tracked changes, read all cells ([0fdfd3a](https://github.com/ChristopherVR/ooxml/commit/0fdfd3ae752d605db5171d66b2355f8a25e85054))
- **teams:** Add session sign-in and send the session on sockets ([1abb030](https://github.com/ChristopherVR/ooxml/commit/1abb03076b9cab5aa1332abed9701e7c30f8a519))
- **teams:** Recurrence end, exceptions and zoned ics export ([fa6a0b0](https://github.com/ChristopherVR/ooxml/commit/fa6a0b08c26dc838b81ce506b3eb1fb6f8f15871))
- **visio:** Evaluate string, angle, point and error ShapeSheet functions ([af348d0](https://github.com/ChristopherVR/ooxml/commit/af348d0f460e5372bbc16573f2827d5ddf9dfbb4))
- **visio:** Follow glued shapes with straight stencil line connectors ([0866862](https://github.com/ChristopherVR/ooxml/commit/0866862d13fef36c0140501b83a7aec605055e9a))
- **chart:** Model series trendlines and error bars ([bd885ce](https://github.com/ChristopherVR/ooxml/commit/bd885ce5b90b318232363f1d801461ef0bce053e))
- **chart:** Fit trendlines and size error bars in data space ([1023d6f](https://github.com/ChristopherVR/ooxml/commit/1023d6f892c4534af9e83b34c638c17d26079bef))
- **chart:** Draw trendlines and error bars in the shared painter ([dcce901](https://github.com/ChristopherVR/ooxml/commit/dcce901233ca1c72580b094c243125c837961b17))
- **xlsx:** Date groups, any number of row fields, custom subtotals ([5e86f18](https://github.com/ChristopherVR/ooxml/commit/5e86f18d1b8f635f8d4ead3b5e52b4a9ee91fc0e))
- **ui:** Group dates, nest row fields and set subtotals per field ([614ac2c](https://github.com/ChristopherVR/ooxml/commit/614ac2c5206fb8b5a7fe538cccbb31ef958d248d))
- **xlsx:** Nest any number of PivotTable column fields ([3b612e4](https://github.com/ChristopherVR/ooxml/commit/3b612e40ba69c5bbcbc2e2f80064f521f334d3e0))
- **ui:** Add further column fields in the PivotTable settings ([a8d540b](https://github.com/ChristopherVR/ooxml/commit/a8d540b4b5292349cca62ee21476d45352b1513e))

### Bug Fixes

- **opc:** Stop reporting digest checks as a valid signature ([9b3cac4](https://github.com/ChristopherVR/ooxml/commit/9b3cac4c24c3a2fd17693fa253ceea6970ca0fe7))
- **pptx:** Guard OCSP responder requests against SSRF ([b223ee0](https://github.com/ChristopherVR/ooxml/commit/b223ee0f2ac593f3b3ac2ec1c452724be4a3fd07))
- **opc:** Guard zip reads against forged sizes and unsafe part names ([39294e9](https://github.com/ChristopherVR/ooxml/commit/39294e97d434e7132a22e39930d262a0d0b281da))
- **digest:** Add timingSafeEqual and a 1M default spin limit ([5efd9c9](https://github.com/ChristopherVR/ooxml/commit/5efd9c95dcb2fa1b5e8d830333b9dce5d253e816))
- **crypto:** Harden agile and standard decryption against hostile input ([b1e7be5](https://github.com/ChristopherVR/ooxml/commit/b1e7be51db6aee35ed91dfcf143a3710d199308a))
- **xlsx:** Bound formula work from names, wildcards, regex and arrays ([bcc5ec4](https://github.com/ChristopherVR/ooxml/commit/bcc5ec43ee4357e9d7b7d571a9f8b83b896c4aa7))
- **xlsx:** Clamp pasted html table spans to the sheet and a cell budget ([776913c](https://github.com/ChristopherVR/ooxml/commit/776913ce48357c521cad63467d2c3ff6885c005c))
- **xlsx:** Mark spills over populated cells, not every row of the ref ([1de1d03](https://github.com/ChristopherVR/ooxml/commit/1de1d03e0e6663253231035dcf0a48d84a205726))
- **xlsx:** Scan carried chart and pivot tags in linear time ([365b079](https://github.com/ChristopherVR/ooxml/commit/365b079a614e29e2a59b813b68c111f31da4438d))
- **automation:** Confine file io by realpath with relative results ([3b0340f](https://github.com/ChristopherVR/ooxml/commit/3b0340fa753c4fa0c483c0715c19693bd5b40b4e))
- **xml:** Bound nesting depth and element count in parseXml ([7441f60](https://github.com/ChristopherVR/ooxml/commit/7441f60925b128da24500833aecb5936d24ee024))
- **opc:** Match attribute names exactly and accept single quotes ([9220247](https://github.com/ChristopherVR/ooxml/commit/922024743255a61b6f39b2ef231dffc533da8b14))
- **math:** Cap LaTeX and OMML nesting and use null-prototype sibling maps ([553cd72](https://github.com/ChristopherVR/ooxml/commit/553cd7232a58d7b979f5065e35d1e9f31c2d48fc))
- **docx:** Bound list start values and letter labels, use null-prototype maps ([4f9360a](https://github.com/ChristopherVR/ooxml/commit/4f9360ae98ea061a556db4a773bed3271dbc4052))
- **diagram:** Null-prototype layout variables and a presentation node budget ([572bf71](https://github.com/ChristopherVR/ooxml/commit/572bf71479c24389793db22dc80f056e090d4264))
- **teams:** Require wss on https pages and flag untrusted configs ([cd8cd90](https://github.com/ChristopherVR/ooxml/commit/cd8cd9058c70d5412c98c83fea14589f7d52cbe7))
- **xlsx:** Tidy float noise in the goal seek result ([3bbb9dd](https://github.com/ChristopherVR/ooxml/commit/3bbb9dd087f2e4ca611899e04e4a36a48b05e499))
- **teams:** Place notification toasts clear of the composer and show mentions without @ ([1e46d6d](https://github.com/ChristopherVR/ooxml/commit/1e46d6dc907b72cbe63359ae94cd4648b5e09697))
- **ui:** Polish the Chat and Calendar apps after a browser pass ([02e5543](https://github.com/ChristopherVR/ooxml/commit/02e5543393713280ab8c941094ef4a282c39ddfc))
- **chart:** Match Excel for extended chart text, labels and fills ([9514ba1](https://github.com/ChristopherVR/ooxml/commit/9514ba19f9624b205da5a64b2ea6f32ea3355d65))
- **xlsx:** Remove unused slicer imports ([3948cbc](https://github.com/ChristopherVR/ooxml/commit/3948cbc08a57b1cb4401a8e329935baf05078098))
- **xlsx:** Soften slicer and timeline style tints ([5640e20](https://github.com/ChristopherVR/ooxml/commit/5640e20a4345f47e2b6980858c80e37ff13d7f68))
- **xlsx:** Save sheets built without a view as the default view ([0246f49](https://github.com/ChristopherVR/ooxml/commit/0246f499ce835acea563c2b7ba120925cfe5b79d))
- **docx:** Refuse typing at the ends of a content-locked block ([3c49b40](https://github.com/ChristopherVR/ooxml/commit/3c49b40f7fcfae5a70015c01364aec2d60e3ec38))
- **geometry:** Draw the wedge callout presets as ECMA-376 defines them ([2a4f2b0](https://github.com/ChristopherVR/ooxml/commit/2a4f2b0b100040a5ab1352f6d36f6a5e64d82a58))
- **math:** Draw the minus sign and space only a binary one ([1620cb0](https://github.com/ChristopherVR/ooxml/commit/1620cb00486131c99437dc13259b5d82c5d7d63f))
- **geometry:** Keep the oval callout on its ellipse ([a98b010](https://github.com/ChristopherVR/ooxml/commit/a98b010ba274ae857d2bd3bc618761a1dce4bb39))
- **teams:** Keep message times strictly increasing per client ([972da6f](https://github.com/ChristopherVR/ooxml/commit/972da6f4bd662b72fd4eb8dacfa0cdf258694d92))
- **site:** Keep teams consent and formula rules in the new assistant ([7e43888](https://github.com/ChristopherVR/ooxml/commit/7e43888029e8ff1108a0e7b8fb9e7450d47b24bb))

### Refactor

- **pptx:** Drop the unused jszip import from the chart parser ([66f67dc](https://github.com/ChristopherVR/ooxml/commit/66f67dcb464a61015ea3b56fcc6578a29e7016a5))
- **chart:** Move waterfall steps and range into the chart area ([b6fa22a](https://github.com/ChristopherVR/ooxml/commit/b6fa22a987d40b63f3369868083435eba35afa83))
- **chart:** Move number formats, palettes, axis labels, auto title to core ([26bde03](https://github.com/ChristopherVR/ooxml/commit/26bde036faed3663e9a037b8e755e5c517202263))
- **chart:** Move bubble, stock, treemap and sunburst geometry to core ([a465fa6](https://github.com/ChristopherVR/ooxml/commit/a465fa63dfd1f15c67a22a97fa5ed9c97d2965e8))
- **pptx:** Read chart trendlines and error bars from core model ([fa53d97](https://github.com/ChristopherVR/ooxml/commit/fa53d97b442df87b60ac1be85f5e4480bb8fec7a))

### Testing

- **xlsx:** Guard the spill test cell lookups for the linter ([e1810b5](https://github.com/ChristopherVR/ooxml/commit/e1810b5d89d1153edd9da5991adcc929e3546e03))
- **xlsx:** Refresh authored PivotTables in Excel during acceptance ([9901e5b](https://github.com/ChristopherVR/ooxml/commit/9901e5bec604779ba1f5d83aa0e6ecda4adccb0f))
- **teams:** Check every sync room carries the signed session ([e6c386c](https://github.com/ChristopherVR/ooxml/commit/e6c386ca75852e30cba6c7657abbe725fe8b0edb))

### Chores

- **ui:** Drop an unused chart import and clarify the note lookup ([76ed6f1](https://github.com/ChristopherVR/ooxml/commit/76ed6f1bbd263129a0d3950119a8f062ba020d9f))

## [1.13.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.13.0) - 2026-10-15

### Features

- **teams:** Pin and unpin channel messages with a pinned bar ([00a4c60](https://github.com/ChristopherVR/ooxml/commit/00a4c603e4b95be5242ec30257a64e4355bc76c4))
- **teams:** Add do not disturb, status messages and idle away ([e0adea1](https://github.com/ChristopherVR/ooxml/commit/e0adea1e772fd89eaec14c87b4874823d62b0912))
- **xlsx:** Add bessel, odd-period, pivot and dynamic functions ([19cb829](https://github.com/ChristopherVR/ooxml/commit/19cb8290a24cf1283180dc125ce07d827876d5e3))
- **ui:** Lay out the shared options dialog like powerpoint's ([a999f52](https://github.com/ChristopherVR/ooxml/commit/a999f526af7aac2c4758e421e939ed0738b694f0))
- **ui:** Show excel's options in the shared options dialog ([c5db5ed](https://github.com/ChristopherVR/ooxml/commit/c5db5ed7cf41314bd2e2e5dfef5c9a8d12e1c2fe))

### Bug Fixes

- **ui:** Translate the ribbon scroll chevron label ([b894992](https://github.com/ChristopherVR/ooxml/commit/b894992014f0aa21f6922f8a55da6db2b12b122e))

## [1.12.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.12.2) - 2026-10-14

### Bug Fixes

- **ui:** Translate swatch, style and scheme names in pptx menus ([#83](https://github.com/ChristopherVR/ooxml/issues/83)) ([bd2908c](https://github.com/ChristopherVR/ooxml/commit/bd2908c03147486699378b99eccbba6cbd5b8efd))
- **ui:** Draw the table background and lines of Themed Styles ([#76](https://github.com/ChristopherVR/ooxml/issues/76)) ([8ea2382](https://github.com/ChristopherVR/ooxml/commit/8ea2382e8654a12e5f8f48d1658c8e872b7c9cc0))

### Documentation

- Fix dead docx-viewer and code of conduct links ([fc53a08](https://github.com/ChristopherVR/ooxml/commit/fc53a08ed6e7a0165eba76564026b8ebad5ea0f8))

## [1.12.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.12.1) - 2026-10-14

### Performance

- **docx:** Cache review data during caret updates ([e03f8c8](https://github.com/ChristopherVR/ooxml/commit/e03f8c82fdb7418e84bc0c041139e969c1633e17))

## [1.12.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.12.0) - 2026-10-14

### Features

- **docx:** Honor measured ordinary-cell paragraph keeping ([d4eba24](https://github.com/ChristopherVR/ooxml/commit/d4eba244e7a90bac3fb8350e39b34dc716a96499))
- **visio:** Count bounded non-fit print tiles ([df10a0a](https://github.com/ChristopherVR/ooxml/commit/df10a0a989a43c3478c9bb4844b358241874d708))
- **ui:** Align word excel and visio toolbar surfaces ([9decf56](https://github.com/ChristopherVR/ooxml/commit/9decf563e3c58be4fd7c767a4a459fad3a45029f))

### Bug Fixes

- **docx:** Refuse merged nested fragment profiles ([46d8b5a](https://github.com/ChristopherVR/ooxml/commit/46d8b5a922097a0a84a48b48d40acd50dc31bc83))
- **docx:** Retain zero row heights for bounded admission ([3ff4272](https://github.com/ChristopherVR/ooxml/commit/3ff42724e5577091af186b5fd7e1f783b1747b03))
- **visio:** Refuse unmeasured print fit-target metadata ([b59d87b](https://github.com/ChristopherVR/ooxml/commit/b59d87b87a40b1713ad4e754c11d28758da69d53))
- **ui:** Restore native touch dragging across office editors ([6dc56a1](https://github.com/ChristopherVR/ooxml/commit/6dc56a1ba920b230d2a2d23572378305e74fe48c))

### Performance

- **docx:** Reduce typing and print layout work ([5b06c49](https://github.com/ChristopherVR/ooxml/commit/5b06c49ece0ecb00bd24c40db9df6ac7777e3525))

### Testing

- **docx:** Measure border and margin startup fit boundaries ([5c87bd9](https://github.com/ChristopherVR/ooxml/commit/5c87bd99873000445bd3e5625af256f9d663e5ed))
- **visio:** Preserve native print-default precedence ([b9e027a](https://github.com/ChristopherVR/ooxml/commit/b9e027af9e4838f2fba8629edfef3c771442d48c))

## [1.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.11.0) - 2026-10-13

### Features

- **visio:** Edit existing local text fields atomically ([cd62ff3](https://github.com/ChristopherVR/ooxml/commit/cd62ff30574677c72820e0dcb9609afefedb5acf))
- **xlsx:** Author bounded pivot report filters ([14b2cfe](https://github.com/ChristopherVR/ooxml/commit/14b2cfe6c985c07ab9d53e67107f58fdf55b29ed))
- **xlsx:** Configure cached report filter selections ([993a5a5](https://github.com/ChristopherVR/ooxml/commit/993a5a5922656ccf90f8eece099a804200a7bc43))
- **xlsx:** Support nested pivot report filters ([550c3a4](https://github.com/ChristopherVR/ooxml/commit/550c3a4a948dcf8623e49c4c7c96c9a4b2e9ebed))

### Bug Fixes

- **pptx:** Honor bounded native visibility timing ([a9a70ee](https://github.com/ChristopherVR/ooxml/commit/a9a70ee8c87abfb32ab3d6999c633073bf5e3ddd))
- **visio:** Restrict existing field choices to local sources ([4b718d5](https://github.com/ChristopherVR/ooxml/commit/4b718d5d178485377044635f9f110d583aabdfe0))
- **docx:** Repeat outer borders on nested table fragments ([1cc842c](https://github.com/ChristopherVR/ooxml/commit/1cc842c520d1efedb702e2d3dc5298f246367904))
- **pptx:** Separate inherited paragraph spacing from direct values ([0c23aac](https://github.com/ChristopherVR/ooxml/commit/0c23aac22831cff4dd4a7dcce79d48ffdaab27b4))
- **docx:** Admit native three-row nested table fragments ([bb5145d](https://github.com/ChristopherVR/ooxml/commit/bb5145d755b34de1ede8c3b7d86f6ae50d583968))
- **docx:** Reflow automatic nested rows by structure ([c0c52ad](https://github.com/ChristopherVR/ooxml/commit/c0c52adbb287cfca5db8eb0a330a954d87e1c3ed))
- **xlsx:** Guard every repeated report column extension ([7a0f768](https://github.com/ChristopherVR/ooxml/commit/7a0f768be908da73f9211632532f26a1f80bb8f8))
- **ui:** Describe measured pivot report filter limits ([e3adfc8](https://github.com/ChristopherVR/ooxml/commit/e3adfc800a994de92d717bcc8cfa3d5aa62be0d4))
- **pptx:** Apply explicit line spacing over inherited paragraphs ([aad8c3d](https://github.com/ChristopherVR/ooxml/commit/aad8c3deba0eb8d4034b208e732136a5fc24cc92))

### Refactor

- **pptx:** Move native effect timing decisions into core ([61e030a](https://github.com/ChristopherVR/ooxml/commit/61e030a0ae01032d36da6211577bf340187052c8))
- **pptx:** Share font and whole-text edits in core ([94be138](https://github.com/ChristopherVR/ooxml/commit/94be138efc09b3eb881436eb07be54af0460fb45))
- **pptx:** Move paragraph and run style scope into core ([3ba3c32](https://github.com/ChristopherVR/ooxml/commit/3ba3c321af80efed2da4c6d58a377070c59b7c07))
- **pptx:** Move paragraph geometry cascade into core ([2dfc204](https://github.com/ChristopherVR/ooxml/commit/2dfc204f3ae6a84fed476073b3aefae261ab8d6b))

### Dependencies

- **deps:** Update production dependencies ([bbd7b53](https://github.com/ChristopherVR/ooxml/commit/bbd7b530c7a15ae48c0c0a2ff4ea7dcdfe2aa9d3))

## [1.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.10.0) - 2026-10-13

### Features

- **xlsx:** Author tabular pivots with multiple measures ([177a04d](https://github.com/ChristopherVR/ooxml/commit/177a04dce47fc620c5d54c32fbdc91a5188e73cc))
- **ui:** Configure multiple pivot value fields ([eede3cb](https://github.com/ChristopherVR/ooxml/commit/eede3cb1b058435cac114e716db834ffe5757685))
- **xlsx:** Support multiple measures in compact pivot layouts ([a58f7c1](https://github.com/ChristopherVR/ooxml/commit/a58f7c106f90f844e2ebe5497e9ece34ae956612))
- **ui:** Enable multi-measure pivot report layouts ([bf559ec](https://github.com/ChristopherVR/ooxml/commit/bf559ec8eb746c7b3a1d1869d04e0a4a51467c94))
- **xlsx:** Support tabular pivot values on rows ([7234296](https://github.com/ChristopherVR/ooxml/commit/72342960fccb8037decc6a411af5b70171a5a821))
- **ui:** Expose pivot values axis settings ([9a6164f](https://github.com/ChristopherVR/ooxml/commit/9a6164f7e0fa3ed23b337a601eba0524c4921323))
- **visio:** Match native general numeric field pictures ([ebf9f7a](https://github.com/ChristopherVR/ooxml/commit/ebf9f7aed842a097fe8d0d622b49846c5729dd48))
- **xlsx:** Support compact and outline pivot row values ([f9e5e70](https://github.com/ChristopherVR/ooxml/commit/f9e5e70bcc839049540f04a35dc5f6b7d60d0f0f))
- **ui:** Enable compact and outline pivot row values ([87535e3](https://github.com/ChristopherVR/ooxml/commit/87535e36cbf34ff04e0811d2db8ab70f15268580))
- **visio:** Format native fractional text field pictures ([ae6b922](https://github.com/ChristopherVR/ooxml/commit/ae6b9228565b246178a71b2ebd016e3736364db6))
- **pptx:** Support native whole-shape fixed opacity ([7b0372e](https://github.com/ChristopherVR/ooxml/commit/7b0372ed918da963bf662a302334e68ccae972e2))
- **visio:** Render explicit iso date field pictures ([ea3b0fa](https://github.com/ChristopherVR/ooxml/commit/ea3b0faf51ab3f37956cfbae7e5649555ee22ce4))
- **xlsx:** Support nested tabular values on rows ([a00cff7](https://github.com/ChristopherVR/ooxml/commit/a00cff761b229bbd4570eefa34dad291290dec10))
- **xlsx:** Author nested values rows in tabular reports ([fc94245](https://github.com/ChristopherVR/ooxml/commit/fc94245e3f5f2caf6529a2daabf4f0e25229c47e))
- **visio:** Offer iso dates in the field dialog ([53ed043](https://github.com/ChristopherVR/ooxml/commit/53ed043f3b2a46e7736f7389eabcbb5f409cd859))
- **xlsx:** Support nested compact and outline row values ([9a56995](https://github.com/ChristopherVR/ooxml/commit/9a56995bcbaa095984639b33034aa62fdb05ffad))
- **xlsx:** Configure nested row values in all report layouts ([f85cf7d](https://github.com/ChristopherVR/ooxml/commit/f85cf7d8c2580d5b4bc1b0fb8a0451efe577dc9a))
- **xlsx:** Place row values between two pivot fields ([a8ad158](https://github.com/ChristopherVR/ooxml/commit/a8ad158fd445a23eeef478e8b2f1d93c0e4e3ac7))
- **xlsx:** Configure between-field values placement ([07357bd](https://github.com/ChristopherVR/ooxml/commit/07357bde39824b7f433be2d6b7e7529b1ed041b0))
- **xlsx:** Place pivot values before two row fields ([3e77360](https://github.com/ChristopherVR/ooxml/commit/3e77360b8c63d7f82c874e5ce013bee93b55bd48))
- **xlsx:** Configure values before row fields ([4f33bd0](https://github.com/ChristopherVR/ooxml/commit/4f33bd0d2e27dd113ef21aeead69b8940a70b8bb))

### Bug Fixes

- **visio:** Match native decimal rounding and scientific display ([0c0f505](https://github.com/ChristopherVR/ooxml/commit/0c0f5054904f40bf76342767a5c708989323c152))
- **docx:** Paint nested table frames in print layout ([0415699](https://github.com/ChristopherVR/ooxml/commit/04156990666eb0a9f7b449c78266000578ea3797))
- **docx:** Align nested print text with cell frames ([66a9030](https://github.com/ChristopherVR/ooxml/commit/66a9030394475733f58f06541206274e27652c15))
- **xlsx:** Normalize Values headers during pivot conversion ([231be1f](https://github.com/ChristopherVR/ooxml/commit/231be1f2c3eb74521ede5e6f818753c15f3451e5))
- **xlsx:** Check pivot budgets before allocating headers ([ccfc390](https://github.com/ChristopherVR/ooxml/commit/ccfc39065ae692a1fe6bfef975545f50e4edf4f8))
- **docx:** Reserve measured nested table border insets ([d59a6ea](https://github.com/ChristopherVR/ooxml/commit/d59a6ea69bad31c395f58caed8160ebac082209f))
- **docx:** Measure parallel table continuation bottoms ([854baa9](https://github.com/ChristopherVR/ooxml/commit/854baa92664b927016425e8b1edaf7148d7d387b))
- **core:** Keep custom-geometry command order through undo and copies ([3ea38e4](https://github.com/ChristopherVR/ooxml/commit/3ea38e4e1bda2a59e7677b3c1783d53a89d1ab75))
- **docx:** Align asymmetric nested borders and paint layers ([7540cb1](https://github.com/ChristopherVR/ooxml/commit/7540cb1e6224298dec801134537512383aee007b))
- **pptx:** Bound legacy opacity image hint admission ([a37cf62](https://github.com/ChristopherVR/ooxml/commit/a37cf62761132b312825d3fe9d317a28317c7e85))
- **pptx:** Refuse unresolved opacity parent timing ([8d71f85](https://github.com/ChristopherVR/ooxml/commit/8d71f852f4f0f4305cf18dbafcb151f6c7fac280))
- **visio:** Render inherited native iso date fields ([2aaa106](https://github.com/ChristopherVR/ooxml/commit/2aaa1064bb88df629aa37299fbd0271c1857d040))
- **visio:** Preserve unmeasured short date locale caches ([0a8e568](https://github.com/ChristopherVR/ooxml/commit/0a8e568bc9d5c19054db6dfc95e856d029f5996f))
- **docx:** Reserve ordinary table border occupancy ([b7c904e](https://github.com/ChristopherVR/ooxml/commit/b7c904edc474c2704075a97ad029890c42b46d7c))
- **docx:** Continue nested footnote cells independently ([9317984](https://github.com/ChristopherVR/ooxml/commit/931798444bea75834fff1b6c3d04ddc1b0489529))
- **visio:** Write native date field and format caches ([81e07a7](https://github.com/ChristopherVR/ooxml/commit/81e07a7b82fbc10e2de04c21947efddaa919d345))
- **docx:** Gate note cuts on authoritative cell stories ([e52268d](https://github.com/ChristopherVR/ooxml/commit/e52268d975814e50130b6d30b29539f201193c97))
- **docx:** Bound independent note cuts to one reference ([752edb8](https://github.com/ChristopherVR/ooxml/commit/752edb8f988980e0edfa0a52591c74a42d65c4e3))
- **docx:** Release consumed nested footnote constraints ([00753c3](https://github.com/ChristopherVR/ooxml/commit/00753c3bb0bc287a1e47072a7c42965822ac8533))
- **pptx:** Preserve native after-state and honor explicit clears ([aed6a6d](https://github.com/ChristopherVR/ooxml/commit/aed6a6d03410a3487589edfa6f57bde243885a45))
- **docx:** Finish nested note tails in balanced columns ([c2cfc99](https://github.com/ChristopherVR/ooxml/commit/c2cfc99df37ae572d650bea9b50d64546199a967))
- **pptx:** Number slide-number fields from the deck's firstSlideNum ([ec9b18d](https://github.com/ChristopherVR/ooxml/commit/ec9b18da409c971d08491b612db228fa32608c8b))
- **pptx:** Keep a:br line breaks soft through an inline text edit ([02e40ae](https://github.com/ChristopherVR/ooxml/commit/02e40aed4dc8388676d5b852d73e5065d1b3846f))
- **pptx:** Drop cleared cell fills and borders when the style changes ([99dbeba](https://github.com/ChristopherVR/ooxml/commit/99dbebabe7fd885998c52360610781e10ad3bca4))
- **visio:** Refresh measured inherited system date fields ([9eaf6b8](https://github.com/ChristopherVR/ooxml/commit/9eaf6b86c522596ac1ce4ba9112cfa797de5b0a7))
- **visio:** Refresh validated inherited english long dates ([f80dd00](https://github.com/ChristopherVR/ooxml/commit/f80dd00cdf77ecc13bf6b56d63acd44552b31a91))

### Testing

- **visio:** Cover native fraction approximation boundaries ([b92ced3](https://github.com/ChristopherVR/ooxml/commit/b92ced30232d2c916394abfab15bd718c59c8e97))
- **docx:** Record native long interacting note continuations ([327efc9](https://github.com/ChristopherVR/ooxml/commit/327efc9c91f5bd2491a0ee71ed63dd6eb55be92a))

### Styling

- **visio:** Format native boundary regression ([8fd285d](https://github.com/ChristopherVR/ooxml/commit/8fd285d5a90976f7ef02e654b3f056b79d2120f5))

## [1.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.9.0) - 2026-10-13

### Features

- **docx:** Improve footnote flow and print editing ([2fff641](https://github.com/ChristopherVR/ooxml/commit/2fff64125254edb739e874101007b189a1609a19))
- **xlsx:** Add sparkline pivot and print workflows ([bb34ffb](https://github.com/ChristopherVR/ooxml/commit/bb34ffb060b12049a780b68fc3c0ff3db0b4682a))
- **visio:** Match native routing and shape data behavior ([be1519c](https://github.com/ChristopherVR/ooxml/commit/be1519c203226dd531a3b147b9f2a532cd1945ba))
- **pptx:** Add rich search and cross-deck slide clipboard ([736dbf9](https://github.com/ChristopherVR/ooxml/commit/736dbf94f7fac5226accea2e942db2e5f9e08063))
- **docx:** Support native footnote columns across compatibility modes ([8033fec](https://github.com/ChristopherVR/ooxml/commit/8033fece4e1f8030216fca267939aea4587f2fc5))
- **xlsx:** Add hierarchical pivots and sparkline date axes ([81001cd](https://github.com/ChristopherVR/ooxml/commit/81001cd74e185a4a507e0b1524f1b1998333273a))
- **pptx:** Edit rich chart titles across viewer bindings ([e27970e](https://github.com/ChristopherVR/ooxml/commit/e27970e7791e8b1d2287619aa338ac907e25758d))
- **xlsx:** Author compact and outline pivot layouts ([611f377](https://github.com/ChristopherVR/ooxml/commit/611f37708c99b86e2a220f3c90458c54154a3c8b))
- **xlsx:** Render rich print header formatting ([ca16fe3](https://github.com/ChristopherVR/ooxml/commit/ca16fe39e5bc39cecf82ce57611f3d2062147d5b))
- **pptx:** Replace chart labels with coherent workbook updates ([df616f7](https://github.com/ChristopherVR/ooxml/commit/df616f7f14674af9e41fd579b6860280ef45b9ac))

### Bug Fixes

- **xlsx:** Write native-compatible typed pivot caches ([a4ace48](https://github.com/ChristopherVR/ooxml/commit/a4ace48e4fb207971c60f570698d20c6f72bdc6f))
- **visio:** Match native field casing and curved walking glue ([7238edb](https://github.com/ChristopherVR/ooxml/commit/7238edb1e571320ae2e50f40946ce963a89a24a3))
- **docx:** Paginate footnotes referenced inside body tables ([e137736](https://github.com/ChristopherVR/ooxml/commit/e137736a5c11cc791f4a02da87e3f517205de1e4))
- **docx:** Retain cell padding when splitting table footnotes ([0e36444](https://github.com/ChristopherVR/ooxml/commit/0e36444a381f527d8cd03729e7bedd079ef3d29e))
- **pptx:** Preserve chart workbooks across repeated saves ([b684d66](https://github.com/ChristopherVR/ooxml/commit/b684d66f7da744b8d322178e9db0b5df05fcf0fa))
- **visio:** Match native corner curves and text placement ([0b50379](https://github.com/ChristopherVR/ooxml/commit/0b50379d172a1c8e50b8bd849c03d0713f31a6e5))
- **xlsx:** Preserve conflicting pivot layout definitions ([333c74d](https://github.com/ChristopherVR/ooxml/commit/333c74d403380c141becf9ccb3bc573d8c35e5b5))
- **docx:** Paginate nested table notes and guard source structure ([f67b8c3](https://github.com/ChristopherVR/ooxml/commit/f67b8c3491464230a3f8fd9dddf7654615d37af5))
- **visio:** Check supplied obstacles along corner curves ([59b3fa5](https://github.com/ChristopherVR/ooxml/commit/59b3fa52b867a7adff98bacd0ab08edefab10a53))
- **pptx:** Typecheck clipboard fixture without build output ([ee3769f](https://github.com/ChristopherVR/ooxml/commit/ee3769ffce40280cde48317020fb62b858e4a6ed))

### Testing

- **docx:** Remove unused round-trip test import ([9c913bd](https://github.com/ChristopherVR/ooxml/commit/9c913bdce9a207f063a48414658ab6844083c98d))

## [1.8.4](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.8.4) - 2026-10-12

### Bug Fixes

- **xlsx:** Rebind self references when copying sheets ([#55](https://github.com/ChristopherVR/ooxml/issues/55)) ([896fb0f](https://github.com/ChristopherVR/ooxml/commit/896fb0f3bcb5a3c6ac367464a8264e63256c040c))

## [1.8.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.8.3) - 2026-10-12

### Bug Fixes

- **xlsx:** Keep hidden records in place when sorting ([#53](https://github.com/ChristopherVR/ooxml/issues/53)) ([d073bec](https://github.com/ChristopherVR/ooxml/commit/d073bec4b4049f523893090fe069d94f28cc1014))

### Testing

- **pptx:** Isolate the raw-key inspector test and widen a perf margin ([e66aaec](https://github.com/ChristopherVR/ooxml/commit/e66aaec24adc0b68472eae1fc42aa4598e09c352))

## [1.8.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.8.2) - 2026-10-11

### Testing

- **ui:** Keep each DOM environment and test state in its own worker ([6d52bec](https://github.com/ChristopherVR/ooxml/commit/6d52bec41343129aa621e11e173fe3c706e82b6e))

### Styling

- Fix the oxfmt and oxlint warnings outside the viewers ([cd66f32](https://github.com/ChristopherVR/ooxml/commit/cd66f324a45aad1d9bd680d1518f0dbe8baf8fc3))

## [1.8.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.8.1) - 2026-10-10

### Bug Fixes

- **xlsx:** Reject insertions that discard boundary data ([#49](https://github.com/ChristopherVR/ooxml/issues/49)) ([ee4414d](https://github.com/ChristopherVR/ooxml/commit/ee4414d90569b64f940428108297a5096a6f355f))

### Testing

- **ci:** Share workers across core test files ([a3087e5](https://github.com/ChristopherVR/ooxml/commit/a3087e55b8ac838a6d379cdcd3d05d77870e7c7b))

## [1.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.8.0) - 2026-10-10

### Features

- **color:** Add the Office theme colour palette to the color area ([646b6b5](https://github.com/ChristopherVR/ooxml/commit/646b6b532a304013f0c8783801ab3401de8a1950))
- **visio:** Add AutoConnect arrows with a Quick Shapes mini toolbar ([55c5f4b](https://github.com/ChristopherVR/ooxml/commit/55c5f4bb7652d7f3ea70515357ab4815b8461b72))
- **visio:** Read the document stencil and drop masters as instances ([d42becb](https://github.com/ChristopherVR/ooxml/commit/d42becbf8a535bc31032f0b46302cbd5f0c75a50))
- **visio:** Route right-angle connectors around placeable shapes ([4acecba](https://github.com/ChristopherVR/ooxml/commit/4acecba8ed23fd56f769aa9398c9ce1997f0eade))
- **visio:** Resize, rotate and format stencil instances like Visio ([9065221](https://github.com/ChristopherVR/ooxml/commit/90652214da054224a7437ddcd05aa504577b9c24))
- **visio:** Offer resize, move, rotate and formatting on stencil shapes ([6795c0e](https://github.com/ChristopherVR/ooxml/commit/6795c0ed6106f781178a49aecefd687993998479))
- **ribbon:** Add a core area for the ribbon add-in tab descriptor ([7b2fa48](https://github.com/ChristopherVR/ooxml/commit/7b2fa48d2562d7483e03acf573e74404342b8f2a))
- **visio:** Make ribbon add-in tabs a prop and event of every binding ([6e6a157](https://github.com/ChristopherVR/ooxml/commit/6e6a157bbced977145d428e2ca01168e0a413deb))
- **visio:** Draw line jumps and toggle them from Design > Connectors ([842ddbb](https://github.com/ChristopherVR/ooxml/commit/842ddbb2f64602a3c201678d73bb01aa45cfd9d7))
- **visio:** Add the Ruler & Grid dialog, saved to the page ([f6646a8](https://github.com/ChristopherVR/ooxml/commit/f6646a84815af9148b7e18351eb4b2488b47d6d4))
- **visio:** Add the Snap & Glue dialog, saved to the drawing ([f96c927](https://github.com/ChristopherVR/ooxml/commit/f96c927906a6e4d6872b4667439726460d91dd61))
- **visio:** Insert a horizontal legend from Data > Insert Legend ([92ac505](https://github.com/ChristopherVR/ooxml/commit/92ac5055f1325d1bff1472d822d31d027d80455c))
- **visio:** Edit instances of group masters as Visio saves them ([9c75d99](https://github.com/ChristopherVR/ooxml/commit/9c75d99290521b8dfb7af625ff340612e25ee3e0))
- **visio:** Edit stencil groups and their parts in the viewer ([977bc39](https://github.com/ChristopherVR/ooxml/commit/977bc397b2255bfc8e10462dadfec63544a3816c))
- **text:** Add the fonts' design advance widths, regular and bold ([15f7eeb](https://github.com/ChristopherVR/ooxml/commit/15f7eebb692c4cf43d8febdd49070e583daef22a))
- **visio:** Size shapes from their text as Visio does ([e709f5f](https://github.com/ChristopherVR/ooxml/commit/e709f5fd055d76b50153f2271f5544b29ac05d02))
- **visio:** Lay Visio's Dynamic connector out again, as Visio saves it ([24cbff5](https://github.com/ChristopherVR/ooxml/commit/24cbff57daa30ef5b2d445ec24c36c6c5b36a681))
- **visio:** Offer glue and end handles on stencil shapes and connectors ([7d815b9](https://github.com/ChristopherVR/ooxml/commit/7d815b9f29508f5427a70abcab7728d9a57a785d))
- **visio:** Drop the Dynamic connector from the Document Stencil ([93eb00a](https://github.com/ChristopherVR/ooxml/commit/93eb00ae70b5ffd830c7644a1910fac39faf7b68))
- **visio:** Delete, copy, order, group and re-master stencil shapes ([d46f268](https://github.com/ChristopherVR/ooxml/commit/d46f2688d1498ba11ed6060a1c340e4843e3fa2a))
- **visio:** Save picked theme colours as Visio's theme formulas ([90995ba](https://github.com/ChristopherVR/ooxml/commit/90995ba8ad94e1b82f277a4c44405a3b77236a5f))
- **visio:** Pick theme colours that follow the page theme ([d29c9c7](https://github.com/ChristopherVR/ooxml/commit/d29c9c7b8ae343821db3461ca55af2283d6a19ef))
- **visio:** Edit line ends, line cap and corner rounding ([a856227](https://github.com/ChristopherVR/ooxml/commit/a85622756c98334e02653873769299a44a002f57))
- **visio:** Add stencil masters to a drawing and drop instances of them ([92474f8](https://github.com/ChristopherVR/ooxml/commit/92474f8007c1c542d524c0a4e952e8423052e4c7))
- **visio:** Build the sample drawing from stencil master instances ([1875739](https://github.com/ChristopherVR/ooxml/commit/1875739c832d19c78f687c2538db4a9d1b63aa5e))

### Bug Fixes

- **pptx:** Verify certificate chains with node:crypto, not node-forge ([51e6312](https://github.com/ChristopherVR/ooxml/commit/51e6312aa152a47ac11a6beced49b373adf0fb68))
- **visio:** Keep right-angle routes straight between close shapes ([9cdc70e](https://github.com/ChristopherVR/ooxml/commit/9cdc70e731bc50b580c90112eff53b41a4fd3c51))
- **visio:** Edit drawn shapes beside point glue and free connectors ([ba77be8](https://github.com/ChristopherVR/ooxml/commit/ba77be8bb626c0c5ae523a258f1966a1c87869c4))
- **visio:** Find master Scratch and Connections rows named from one ([e371a7c](https://github.com/ChristopherVR/ooxml/commit/e371a7cd5b16e8d827369e1c8ad65bcefc31b67b))
- **visio:** Keep a dropped shape's size cached beside its pin ([db60177](https://github.com/ChristopherVR/ooxml/commit/db601772e28ec9913cac6435139f3e469d7fcd34))
- **xlsx:** Rebase relative rules before deleting their anchors ([#47](https://github.com/ChristopherVR/ooxml/issues/47)) ([779768d](https://github.com/ChristopherVR/ooxml/commit/779768db3549cfd3c395aee779cabfa75e007feb))
- **xlsx:** Keep table filters on their source columns ([#51](https://github.com/ChristopherVR/ooxml/issues/51)) ([5368355](https://github.com/ChristopherVR/ooxml/commit/536835596eeb7ffee3908c8b75ea5f6db5191f42))
- **xlsx:** Decode windows-1252 CSV bytes without relying on the runtime ([4c371aa](https://github.com/ChristopherVR/ooxml/commit/4c371aad3f99eb98e9d478dec6e844dd1831e8df))

### Refactor

- **geometry:** Move the orthogonal connector router out of pptx ([7628894](https://github.com/ChristopherVR/ooxml/commit/7628894c847d098846b7250e8cf7cfee0b8e1ecd))
- **ui:** Move Excel and Word colour pickers onto the shared grid ([ab332b6](https://github.com/ChristopherVR/ooxml/commit/ab332b6ed7a4b80bc5016de05efb3fad694c85de))
- **visio:** Format date-picture tokens through a switch ([069774b](https://github.com/ChristopherVR/ooxml/commit/069774bdfdf476f52fef96032beb7995399e931b))

### Documentation

- **visio:** Format the Visio and ooxml-ui READMEs ([cd76ee2](https://github.com/ChristopherVR/ooxml/commit/cd76ee27e0961385949517e7e95a8405aecbcf35))

### Testing

- **visio:** Align stencil-instance tests with the merged behaviour ([1f184fd](https://github.com/ChristopherVR/ooxml/commit/1f184fde8172da3c5fee2d204b401a11e57633b7))
- **visio:** Drop an unused import from the master move tests ([15a50f9](https://github.com/ChristopherVR/ooxml/commit/15a50f997d72e3ae4990e368a071001ad0ae3e4b))
- **visio:** Prove the instance-based sample takes every shape command ([65e5427](https://github.com/ChristopherVR/ooxml/commit/65e5427b27c1e983807c2f060f571c3dc36be59a))

### Styling

- Apply oxfmt to files drifted from the formatter ([daeabf2](https://github.com/ChristopherVR/ooxml/commit/daeabf26125af866f90359ac8a5716234d5b8b36))

### Chores

- **ci:** Drop prettier leftovers and align oxfmt range ([6b85898](https://github.com/ChristopherVR/ooxml/commit/6b858982d1cbf2539cb523122d2ab048b6343ee8))

## [1.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.7.0) - 2026-10-10

### Features

- **visio:** Add createSampleVsdx, an editable sample drawing ([a8f4f7d](https://github.com/ChristopherVR/ooxml/commit/a8f4f7d1c378ce3a011b6638dedc8c8abb02acc1))
- **geometry:** Share arrow-key nudges and Shift angle snapping ([a839871](https://github.com/ChristopherVR/ooxml/commit/a8398713b97bcc9a193e6bd85aba51c55066eba8))
- **visio:** Nudge with arrow keys and snap moves to the grid ([efacb75](https://github.com/ChristopherVR/ooxml/commit/efacb75c896f64a7252b9200c5e0e0d4ba0f13e9))
- **visio:** Edit the text of stencil (master) instances ([672e65c](https://github.com/ChristopherVR/ooxml/commit/672e65cc1df75dc5cfbb8639938413c7d5e089c2))
- **visio:** Edit formatted, field and partial text of stencil shapes ([2779656](https://github.com/ChristopherVR/ooxml/commit/27796562ef728a6be884967e9ed84323c480c16b))
- **visio:** Add Layer Properties as Visio's dialog, saved to the drawing ([8091265](https://github.com/ChristopherVR/ooxml/commit/809126590cbae8e7e41c80e3261754fe2afbb0ee))

### Bug Fixes

- **visio:** Report refused edits in plain words ([41f6e2e](https://github.com/ChristopherVR/ooxml/commit/41f6e2e3cc3dbca4213f79530c802269e3da6603))

### Testing

- **core:** Fuzz the xml, formula, number format and hyperlink parsers ([c6911a0](https://github.com/ChristopherVR/ooxml/commit/c6911a00f79fb07eab294d885b760452b4bdaf72))

### Build & CI

- Scope write permissions to jobs and look up date tokens in a map ([c6021c4](https://github.com/ChristopherVR/ooxml/commit/c6021c46cb93d7531d7b45ec713c74fe81510104))

### Styling

- **visio:** Format the stencil-instance text test ([87608ae](https://github.com/ChristopherVR/ooxml/commit/87608aeb6c37839967137bbdc634fed643e7410b))

## [1.6.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.6.2) - 2026-10-09

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group across 1 directory with 6 updates ([#43](https://github.com/ChristopherVR/ooxml/issues/43)) ([e3a4861](https://github.com/ChristopherVR/ooxml/commit/e3a4861279b8d2bbf3b869617329eddb953b7838))

## [1.6.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.6.1) - 2026-10-09

### Bug Fixes

- **pptx:** Paint the outline gradient of chart line series ([#41](https://github.com/ChristopherVR/ooxml/issues/41)) ([158d44b](https://github.com/ChristopherVR/ooxml/commit/158d44bd79582591697e9d6ef8ccc5311dc6d1f4))

## [1.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.6.0) - 2026-10-09

### Features

- **visio:** Create freeform, pencil and arc paths ([eeb6956](https://github.com/ChristopherVR/ooxml/commit/eeb69560e18ce57e7e7dac4cfaf5ab8594525b55))
- **visio:** Change a local shape's outline to a basic shape ([8c808e9](https://github.com/ChristopherVR/ooxml/commit/8c808e962df0171d9d5057f18ec58af63b527ffa))
- **visio:** Add change case and format painter commands ([85440e1](https://github.com/ChristopherVR/ooxml/commit/85440e1b6a88608c297de91157648a057dda0102))
- **visio:** Add quick style and outer shadow format edits ([385f163](https://github.com/ChristopherVR/ooxml/commit/385f1635aa27b5f5fbfb591565b9ed599009efb2))
- **visio:** Insert pictures and edit shape links and screentips ([d17698c](https://github.com/ChristopherVR/ooxml/commit/d17698c6345dd5b873c0141e661c04ec07235cf9))
- **visio:** Add group-shapes and ungroup-shape edits ([1e905d7](https://github.com/ChristopherVR/ooxml/commit/1e905d7149631242ceb2909ca45b4701739d56a7))
- **visio:** Glue straight connectors to shapes with native dynamic glue ([e4970fa](https://github.com/ChristopherVR/ooxml/commit/e4970fa5cef4f8c6f3a131642e101a0141f4684d))
- **visio:** Add page setup, page properties and page decoration edits ([f473bd4](https://github.com/ChristopherVR/ooxml/commit/f473bd4804ade69b89e3b0aad9a5903c5735b680))
- **visio:** Keep auto size on standard sizes and match paper sizes ([5760f7b](https://github.com/ChristopherVR/ooxml/commit/5760f7ba03789026ccbb13dcd47e462c18053a55))
- **visio:** Add page themes and glow, soft edge and reflection effects ([709bd22](https://github.com/ChristopherVR/ooxml/commit/709bd2287e86a689eff8cb3b674f95f6da755d00))
- **visio:** Add comments, subprocess, diagram checks and shape reports ([6fc89d0](https://github.com/ChristopherVR/ooxml/commit/6fc89d019990be3baa2a71acac8fbe25a386f566))
- **visio:** Plan create new and create from selection subprocesses ([f52bbf1](https://github.com/ChristopherVR/ooxml/commit/f52bbf17e13df75a38c864d035d2d6ff594f92df))
- **visio:** Add stencil outlines, containers and callouts ([7a28511](https://github.com/ChristopherVR/ooxml/commit/7a28511f983a8c316968d8e01f5308894bc41118))
- **visio:** Edit shape data and save linked external data recordsets ([ca13e1d](https://github.com/ChristopherVR/ooxml/commit/ca13e1d184087b32cb03e8e5a727ec5fc0d362cf))
- **visio:** Add data import tables and data graphic edit planning ([350c37a](https://github.com/ChristopherVR/ooxml/commit/350c37a38e0a5809456aa02973d8ebfbb07c5030))
- **ui:** Enable the visio data tab with import, linking and data graphics ([fc88751](https://github.com/ChristopherVR/ooxml/commit/fc887514fc44310a895f4183fb903be415e951a6))
- **visio:** Add connection points, point glue and connector routes ([25c47f8](https://github.com/ChristopherVR/ooxml/commit/25c47f883bd89cdbe9f74799baea0ec0c9dee438))
- **visio:** Re-route glued connectors for move previews ([40e4dc5](https://github.com/ChristopherVR/ooxml/commit/40e4dc5d8276ae50531a872b86322bb0b9a47dc8))
- **visio:** Add re-layout, auto align, layer assignment and guide edits ([c4c9cb2](https://github.com/ChristopherVR/ooxml/commit/c4c9cb2dec0579c595fc0d6be0787fd1da4e8cd6))
- **visio:** Assign mixed layers in one transaction and paste text boxes ([3fedc6d](https://github.com/ChristopherVR/ooxml/commit/3fedc6dffe13ccaa1e6a100e33b90619b273ec23))
- **visio:** Add text dialog formatting, text block placement and text fields ([30f680b](https://github.com/ChristopherVR/ooxml/commit/30f680bacbb4783fdaddc62f25c6cfebc10b0f5d))
- **visio:** Add text dialog, text block and text draft helpers ([438a552](https://github.com/ChristopherVR/ooxml/commit/438a5529b051a601b7849b69fc3255e3d98ebd3d))

### Bug Fixes

- **visio:** Show one colour rule when every value is equal ([00bc35c](https://github.com/ChristopherVR/ooxml/commit/00bc35c94781e428bca99820aca216d7030cf73e))
- **pptx:** Save the size of empty table cell paragraphs ([5f73df1](https://github.com/ChristopherVR/ooxml/commit/5f73df19e7c77690d55cc1c33f1792d76d18851a))
- **visio:** Resolve code scanning alerts in connectors and links ([b370053](https://github.com/ChristopherVR/ooxml/commit/b370053ed6d6f96bb3ae9caeb84f3973a99ba9f8))

## [1.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.5.0) - 2026-10-09

### Features

- **visio:** Create every basic shapes outline ([10e2e82](https://github.com/ChristopherVR/ooxml/commit/10e2e825b041ff9dec6cf2555234f386c86ddfac))

### Bug Fixes

- **xlsx:** Clear stale filter row state ([#36](https://github.com/ChristopherVR/ooxml/issues/36)) ([158f6cc](https://github.com/ChristopherVR/ooxml/commit/158f6ccfb54b6965dedda325d2cc2df3adb187ef))

## [1.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.4.0) - 2026-10-08

### Features

- **visio:** Preserve rich replacements and set fixed page dimensions ([8882860](https://github.com/ChristopherVR/ooxml/commit/8882860df98992b16e6c0ac83666f7d69dab7bc8))

### Bug Fixes

- **ui:** Restore CI after the Visio find and replace changes ([f0ca01d](https://github.com/ChristopherVR/ooxml/commit/f0ca01d6618346cee74b723cfb9cb16f61eb1cb3))
- **xlsx:** Correct table, subtotal, save and sheet protection behavior ([#32](https://github.com/ChristopherVR/ooxml/issues/32)) ([af31ec6](https://github.com/ChristopherVR/ooxml/commit/af31ec670c229eabb8515e04bacf9f2c277ef053))
- **visio:** Resolve open code-scanning alerts ([a6bb188](https://github.com/ChristopherVR/ooxml/commit/a6bb188c4da9285a09589f6716b112aee82edb8b))

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

## [1.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.3.0) - 2026-10-08

### Features

- **visio:** Enable source-backed formatting and shape ordering ([c39f7be](https://github.com/ChristopherVR/ooxml/commit/c39f7bee397d27afa31155a96c01997122402773))
- **visio:** Enable multi-selection formatting and arrangement ([fb70098](https://github.com/ChristopherVR/ooxml/commit/fb70098a2b100d6ec37cd091acd618c91477cfb2))
- **visio:** Enable rich formatting and source duplication ([d50e388](https://github.com/ChristopherVR/ooxml/commit/d50e388f9190809d6a860894663cdbf774ca4dca))
- **visio:** Format proven inherited text cells ([cbb4b20](https://github.com/ChristopherVR/ooxml/commit/cbb4b20c66effb2f2f019a6f9c5ec7f83fa07608))
- **visio:** Enable source-backed shape clipboard ([2c13c1f](https://github.com/ChristopherVR/ooxml/commit/2c13c1f39998cf37e83d3949a6685f84f4b16e4d))
- **visio:** Delete reference-closed shape selections ([d02ed0e](https://github.com/ChristopherVR/ooxml/commit/d02ed0ebb1f97622436ef0944838eaefed9f7127))
- **visio:** Create editable blank drawing packages ([4bcb713](https://github.com/ChristopherVR/ooxml/commit/4bcb71385e260240bbd03e1349fc4ff020327bd7))
- **visio:** Enable new drawings and pointer selection gestures ([75ac409](https://github.com/ChristopherVR/ooxml/commit/75ac409e5e67c23203c765d3aa472b6817853090))
- **visio:** Add source-proven anchored shape resizing ([cff07b8](https://github.com/ChristopherVR/ooxml/commit/cff07b8d9d7521819f2f4c3c514d77ca77d1638c))
- **visio:** Enable resize handles and size and position pane ([7601406](https://github.com/ChristopherVR/ooxml/commit/76014064de44defbf80208cd0fab1f33ef17c00b))
- **visio:** Add text boxes and preserve logical text paragraphs ([cbc47ff](https://github.com/ChristopherVR/ooxml/commit/cbc47ffc77cd8145c5e6b633a3dd87a105ed4072))
- **visio:** Add native paint patterns and transparency edits ([3a9ba13](https://github.com/ChristopherVR/ooxml/commit/3a9ba136f30d71b030af7cb86eecceed1ce49e3d))
- **visio:** Add scoped replacement plans and SVG hairlines ([79fb8e8](https://github.com/ChristopherVR/ooxml/commit/79fb8e8f6b572a3b7d53d8ba660626f7d49a7e9d))

### Bug Fixes

- **pptx:** Write cell properties into an empty a:tcPr ([22e8a3b](https://github.com/ChristopherVR/ooxml/commit/22e8a3b9661b4dada517df5d24d47e8eb3fa94e9))
- **xlsx:** Read formula sheet prefixes without a backtracking regex ([4a19c87](https://github.com/ChristopherVR/ooxml/commit/4a19c87ce84643af7af28e22abb7917c7efc9771))

## [1.2.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.2.1) - 2026-10-08

### Bug Fixes

- **pptx:** Keep unedited empty table cells free of a:tcPr ([01d4f3d](https://github.com/ChristopherVR/ooxml/commit/01d4f3d36d5acd4fb795b4f33018efa0e3482b06))
- **pptx:** Default an absent c:gapWidth to 150 ([e16f565](https://github.com/ChristopherVR/ooxml/commit/e16f5651541cfbba9b7a1280e58463c041e507d9))
- **xlsx:** Format selection statistics with the cell number format ([649f556](https://github.com/ChristopherVR/ooxml/commit/649f5568b348083aa548b2e819da02435d68d64a))
- **xlsx:** Make the formula number lexeme linear ([9b32d49](https://github.com/ChristopherVR/ooxml/commit/9b32d493d49dde1ba9002da056c4a24a8885af11))

### Performance

- **xlsx:** Prepare the formula graph incrementally ([15dc223](https://github.com/ChristopherVR/ooxml/commit/15dc22334dc6a5561817b24399a4cb0675dae3b4))
- **xlsx:** Shift the formula graph on row and column edits ([e3ef7d8](https://github.com/ChristopherVR/ooxml/commit/e3ef7d8bd7cb29d0c8cdcc6bf8dee29c07cace38))
- **xlsx:** Rename sheet references without rebuilding the graph ([57094bf](https://github.com/ChristopherVR/ooxml/commit/57094bfadb0831e52d08553f7927176c66062a68))
- **xlsx:** Cache formula templates for structural rewrites ([6d477d0](https://github.com/ChristopherVR/ooxml/commit/6d477d0023ceede31a50326f6fd3761bb8d97284))

### Refactor

- **pptx:** Share the chart XML presence check for a:noFill ([ad7bae0](https://github.com/ChristopherVR/ooxml/commit/ad7bae0ea91758a2e7dcb581c2f472da394e5eb4))

### Testing

- **xlsx:** Structural edits while the formula graph is prepared ([67e0de5](https://github.com/ChristopherVR/ooxml/commit/67e0de5f621a1fdb3149a7a261f0d33b9e4073f4))

### Chores

- **xlsx:** Profile structural edits ([b3330b4](https://github.com/ChristopherVR/ooxml/commit/b3330b419664f5fa7494bc1deada2ba8e25cc232))

## [1.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.2.0) - 2026-10-08

### Features

- **chart:** Add the neutral chartSpace model ([2544c31](https://github.com/ChristopherVR/ooxml/commit/2544c31319b5cc723b26a2c37b519719693f62b8))
- **chart:** Parse chart parts from the shared DOM ([49c1b76](https://github.com/ChristopherVR/ooxml/commit/49c1b76e41b5fac972c52a5d8169e9ad14478cfd))
- **docx:** Load chart parts into the document model ([01ce179](https://github.com/ChristopherVR/ooxml/commit/01ce17985b5d5bd0399497af6fe370ae99413a53))
- **opc:** Patch property parts in place and model app statistics ([66c4cf1](https://github.com/ChristopherVR/ooxml/commit/66c4cf1043d73a6df05131d813cbae7f5af6e35e))
- **xlsx:** Model and read sparkline groups ([681f241](https://github.com/ChristopherVR/ooxml/commit/681f2418a0300ffb19287b57928544f4e90b0a95))
- **xlsx:** Lay out sparklines for painting ([d95575a](https://github.com/ChristopherVR/ooxml/commit/d95575ab9d67bc0c96c33181262b3de232214493))
- **xlsx:** Add the Yjs workbook adapter ([6289494](https://github.com/ChristopherVR/ooxml/commit/628949485ba4f14ffda1f131cf6c8b44fc5596bf))
- **xlsx:** Bind edit sessions to shared workbooks ([cd28ab3](https://github.com/ChristopherVR/ooxml/commit/cd28ab35755790f149632bd2dae0ad2a37d5935d))
- **chart:** Write chartSpace parts from the neutral model ([bf6920f](https://github.com/ChristopherVR/ooxml/commit/bf6920fb553ff32c32c3edf9bff652cad3bd71ac))
- **chart:** Accept text bodies given as XML and drop invalid characters ([816830f](https://github.com/ChristopherVR/ooxml/commit/816830fa29a42491d72b835a9b6eb7b5a617f234))
- **xlsx:** Lay out remote selections ([3770bb8](https://github.com/ChristopherVR/ooxml/commit/3770bb85d8d7106fcf67c822533c189e5087e1c1))
- **xlsx:** Let the editor context own the undo history ([46641d7](https://github.com/ChristopherVR/ooxml/commit/46641d76777a94c25897c391c8066d3b057f8212))
- **chart:** Render chartSpace parts to svg ([eb2c12f](https://github.com/ChristopherVR/ooxml/commit/eb2c12f877c0f4c7521a9d71e323120fb9084ca6))
- **docx:** Draw charts in the editor and print layout ([da2ed18](https://github.com/ChristopherVR/ooxml/commit/da2ed1850715cf85d01ecc4f3967aa48d9414348))
- **chart:** Model display units, data tables and walls ([b95531a](https://github.com/ChristopherVR/ooxml/commit/b95531a3ff55f09c83676291c4b4857d1943189c))
- **opc:** Support shared suite files and embedded editing ([41614b1](https://github.com/ChristopherVR/ooxml/commit/41614b10ef62522fe2dceae695b478b53cca293a))

### Bug Fixes

- **pptx:** Keep pptx/ui in the relaxed project the bundlers read ([fb2a0d3](https://github.com/ChristopherVR/ooxml/commit/fb2a0d3224cc8d524baae359de5098003332ef0e))
- **chart:** Paint coincident linear stops as the native one-step ramp ([eabbc5e](https://github.com/ChristopherVR/ooxml/commit/eabbc5e3dc968f0d40246293238ef88ae7b004f4))
- **pptx:** List line breaks in slide titles as spaces in app.xml ([45f496a](https://github.com/ChristopherVR/ooxml/commit/45f496ab747f90f7b8764a295c8d0df8414141c0))
- **pptx:** Export the neutral SmartArt type names from the public entry ([0f081d2](https://github.com/ChristopherVR/ooxml/commit/0f081d260fbaf034129114fcba6137c900dbf846))
- **xlsx:** Report sparklines as shown in the feature notes ([1db5daa](https://github.com/ChristopherVR/ooxml/commit/1db5daacd00458cdd74e6913ea5b6c627bbe6543))
- **chart:** Read the line chart group's own c:smooth ([a5cfd0d](https://github.com/ChristopherVR/ooxml/commit/a5cfd0d45af11e2b2214a9abdc86ce33ba5312be))
- **pptx:** Read chart style numbers from the mc:Fallback ([045faf7](https://github.com/ChristopherVR/ooxml/commit/045faf71cadf05f1c9bc4b3155003abe9520b764))
- **pptx:** Treat a bare data-label switch as on ([637f938](https://github.com/ChristopherVR/ooxml/commit/637f938814baced0d2f72aeca7142e2281db0ca3))
- **pptx:** Declare c15 and c16 prefixes in chart extension writers ([7b93a01](https://github.com/ChristopherVR/ooxml/commit/7b93a010a77c1ef8433f75fc8d2f3ad810659c75))
- **pptx:** Repair chart parts this library once saved with undeclared prefixes ([a5f77af](https://github.com/ChristopherVR/ooxml/commit/a5f77af3bf0a2661af35091da920ca707e4fcb96))
- **xlsx:** Adopt the shared workbook before seeding a room ([3b3aa8e](https://github.com/ChristopherVR/ooxml/commit/3b3aa8e3e4b5d54c062b2d955b0f1008ee9cebc0))
- **pptx:** Build chart style palettes over the deck theme ([7ab9527](https://github.com/ChristopherVR/ooxml/commit/7ab9527743dbb1dc1438d2d3e6e73553b13e54b7))
- **pptx:** Read each table cell paragraph's own layout ([bcc61f3](https://github.com/ChristopherVR/ooxml/commit/bcc61f3b3e98564e50d018a4a37576f3b237fb57))
- **pptx:** Save each table cell paragraph's own alignment ([0d43f35](https://github.com/ChristopherVR/ooxml/commit/0d43f3530d5cefd52b98193be98329b4ec66547b))
- **pptx:** Align every paragraph when a table cell is aligned ([1bb7e7d](https://github.com/ChristopherVR/ooxml/commit/1bb7e7de568a0d8a6808862fd6dc4367782e9686))
- **pptx:** Skip chart axis lines and gridlines set to no line ([c6a9fcb](https://github.com/ChristopherVR/ooxml/commit/c6a9fcb0fb07498acf6db64d9ee9417339a6f2ac))
- **pptx:** Apply a table cell run's character spacing ([6d1ee14](https://github.com/ChristopherVR/ooxml/commit/6d1ee148cbd0ea058ae032a7a3b8fe9cdace1ce1))
- **pptx:** Size an empty table cell from its end paragraph properties ([30da656](https://github.com/ChristopherVR/ooxml/commit/30da656aa60039fff3c912c20cd286dc49055adf))
- **teams:** Bound the content pattern ([78dde2d](https://github.com/ChristopherVR/ooxml/commit/78dde2dbd5f7161febe60f1dcd84586fe7668b4d))
- **xlsx:** Guard chart series edits against prototype keys ([c49e00f](https://github.com/ChristopherVR/ooxml/commit/c49e00f90bc48b2443841bdfa5d21965175496a8))

### Performance

- **xml:** Add a lightweight reader for large plain fragments ([5e0318f](https://github.com/ChristopherVR/ooxml/commit/5e0318facba5e0766dd6d1f26172eb94177fe471))
- **xlsx:** Read worksheet cell data without building a DOM ([d5addd2](https://github.com/ChristopherVR/ooxml/commit/d5addd2352df2b2aead2920136ae38775663bec2))
- **xlsx:** Trust stored values on the first recalculation ([a584a55](https://github.com/ChristopherVR/ooxml/commit/a584a550628a9725f2a637a671883e28d8ca1dc3))
- **xlsx:** Tokenize formulas without slicing the source ([a7ec241](https://github.com/ChristopherVR/ooxml/commit/a7ec241ea393436f4c27d4e7024eef1878460c82))

### Refactor

- **pptx:** Compile the ui helpers under the strict project ([edbff0a](https://github.com/ChristopherVR/ooxml/commit/edbff0a3fd1863efa394da6c9fe826514fda5f7c))
- **visio:** Read the theme through drawingml ([5281182](https://github.com/ChristopherVR/ooxml/commit/528118204a9405f3e8f6dd216fb9d7bdd0c62f93))
- **chart:** Use the Drawing type names ([76bf49c](https://github.com/ChristopherVR/ooxml/commit/76bf49c0a96519816c79375eed1aa9ead84f8b10))
- **xlsx:** Use the Drawing type names ([ab6fc07](https://github.com/ChristopherVR/ooxml/commit/ab6fc07bbf978d27b4f3335676331016a2bf736d))
- **xlsx:** Build chart objects from the shared chart model ([d0a660e](https://github.com/ChristopherVR/ooxml/commit/d0a660e6e54d20ed788594476360cbe8b3db4b9e))
- **diagram:** Add the neutral SmartArt model types ([b8f4e74](https://github.com/ChristopherVR/ooxml/commit/b8f4e7406362570e085c701dd1e342d534fcc048))
- **geometry:** Move the preset shape evaluator out of pptx ([c670910](https://github.com/ChristopherVR/ooxml/commit/c670910349b7f6d6d02c335a551518265efde6a9))
- **diagram:** Move the layout engine out of pptx ([91767c0](https://github.com/ChristopherVR/ooxml/commit/91767c03d4ec9fb2225c47eddd0adc850f187022))
- **pptx:** Update document properties through opc/properties ([a295f6a](https://github.com/ChristopherVR/ooxml/commit/a295f6a2182eb344e6c9e9a6fe70ba5366268b9c))
- **diagram:** Port the dgm:choose walkers to ordered XML ([2dfc037](https://github.com/ChristopherVR/ooxml/commit/2dfc0371bb0d4b72e5a3ef4b4cb71bd1a5cb7f81))
- **diagram:** Move the SmartArt constraint solver into diagram ([bd91ad8](https://github.com/ChristopherVR/ooxml/commit/bd91ad884cf00947957b9620309c885df21d6985))
- **diagram:** Move the SmartArt interpreter model into diagram ([b24d320](https://github.com/ChristopherVR/ooxml/commit/b24d3200af42eda7c1d7fcc7dcf592202e2fc0f8))
- **xlsx:** Write new charts through the shared writer ([2f898a7](https://github.com/ChristopherVR/ooxml/commit/2f898a7c560b3141df55b3544691fe5deefc118f))
- **chart:** Move the svg painter into the chart area ([0f9169d](https://github.com/ChristopherVR/ooxml/commit/0f9169d11c5bf92342bc291fdb3f8ef8d84927c5))
- **pptx:** Build chart models from the neutral parser ([1e38985](https://github.com/ChristopherVR/ooxml/commit/1e389856ae308843d0d86c83b41f6a62284ef1d2))
- **pptx:** Delete the legacy object-tree chart parser ([b4f0f4f](https://github.com/ChristopherVR/ooxml/commit/b4f0f4f8af4b2eefe49749f5b3c1b1ee7492dba9))
- **diagram:** Move the SmartArt hierarchy arranger into diagram ([989744c](https://github.com/ChristopherVR/ooxml/commit/989744c5a2ed121eda9b2b11a37815e295c14740))
- **diagram:** Move the SmartArt layout interpreters into diagram ([3725b73](https://github.com/ChristopherVR/ooxml/commit/3725b7359b5d845012fa7b84b3cddc421446cfbd))

### Documentation

- Describe the xlsx collaboration adapter ([d17cef3](https://github.com/ChristopherVR/ooxml/commit/d17cef34d8cd04f46419dcaf9989a99688b7fecf))

### Testing

- **pptx:** Compare chart parts with the neutral parser on every deck ([58b16be](https://github.com/ChristopherVR/ooxml/commit/58b16be72bdcf27e291ff5b9bebc139db9cd3607))

### Chores

- **xlsx:** Add a load profiler script ([60650a6](https://github.com/ChristopherVR/ooxml/commit/60650a6add08555a3c475b39139d88f36b773aa9))
- **scripts:** Expand every wildcard in package smoke subpaths ([f240a06](https://github.com/ChristopherVR/ooxml/commit/f240a06302ce04102f52a4df11dae529009dbc3b))

## [1.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.1.0) - 2026-10-08

### Features

- **ui:** Enable proven visio group rotation interactions ([be9ca55](https://github.com/ChristopherVR/ooxml/commit/be9ca5586434432f1673d42f5a0a6560ace25d83))
- **docx:** Edit imported list instance starts ([fe839f1](https://github.com/ChristopherVR/ooxml/commit/fe839f108009479d89e105a74a25f4bd8bea6bff))
- **docx:** Track plain paragraph splits and joins ([0b11ba1](https://github.com/ChristopherVR/ooxml/commit/0b11ba1e3599cd082d68862010c4c2576a5b8410))
- **xlsx:** Render imported manual legend layouts ([5173750](https://github.com/ChristopherVR/ooxml/commit/5173750a97a560e50d408d3f2f39df6d162d78d5))

### Bug Fixes

- **docx:** Track complete simple field replacements ([e4a7ccd](https://github.com/ChristopherVR/ooxml/commit/e4a7ccdb6a0eea969ed9fc4b878d6114ed749425))
- **docx:** Preserve field lock and dirty state ([818d8cd](https://github.com/ChristopherVR/ooxml/commit/818d8cd2e0ff0f2ab14b7da49b211f296d43cec6))
- **docx:** Retain locked caches during field updates ([9cad7c9](https://github.com/ChristopherVR/ooxml/commit/9cad7c9b61fd76d900cef945f6766547e164e64e))
- **docx:** Repair complex field lock metadata after edits ([93b8b4e](https://github.com/ChristopherVR/ooxml/commit/93b8b4e9662c5aaf0bb7a94f599492d0441ffa93))
- **docx:** Exclude bookmarked tracked paragraph splits ([fcd6cb7](https://github.com/ChristopherVR/ooxml/commit/fcd6cb7caec0596511268f8f0799d518c9331cf1))

## [1.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@1.0.0) - 2026-10-07

### Features

- **xlsx:** Author chart series gradients with shared controls ([a932dbd](https://github.com/ChristopherVR/ooxml/commit/a932dbd724eb5bcf6f34473bd5e6f1fc80c07849))
- **docx:** Resolve inline object revisions in shared review ([af12a22](https://github.com/ChristopherVR/ooxml/commit/af12a22e52ce03c3ce48c1b2fd41d61a0fcce91b))
- **docx:** Resolve note revisions in document history ([bc485ab](https://github.com/ChristopherVR/ooxml/commit/bc485abfb662493b8efa31fd96653b92c0954ac0))
- **xlsx:** Edit gradient stop brightness with shared color logic ([a49baa4](https://github.com/ChristopherVR/ooxml/commit/a49baa4d275182dd89bb3bd61fd5b7c9e2e719db))
- **xlsx:** Add shared gradient direction gallery ([2fff312](https://github.com/ChristopherVR/ooxml/commit/2fff3122b914ed8421128393bdcd8d937b26116c))
- **visio:** Render saved linear gradient strokes ([376480f](https://github.com/ChristopherVR/ooxml/commit/376480f823d76dcc0e9b71ace28611b6b885e755))
- **docx:** Resolve tracked paragraph marks in shared review ([f953d21](https://github.com/ChristopherVR/ooxml/commit/f953d211fd7f883e9f1eecbedb11b43d2cfc4ad3))
- **xlsx:** Drag gradient stops with shared live previews ([03fe589](https://github.com/ChristopherVR/ooxml/commit/03fe589bf37ad48b8e879a4855047586ae2e105b))
- **docx:** Resolve header and footer revisions with the body ([1229478](https://github.com/ChristopherVR/ooxml/commit/12294785b225730cee6b75816bc5fec2fd7a1e11))
- **docx:** Resolve inline object formatting history ([9689395](https://github.com/ChristopherVR/ooxml/commit/9689395a265d78a0f472f4880b6191130d2a9b43))
- **docx:** Project prior inline object formatting ([73691b8](https://github.com/ChristopherVR/ooxml/commit/73691b88ba16cf53b10aaaf68696ecb1c95980e8))
- **visio:** Translate local straight lines through shared edits ([856a0e1](https://github.com/ChristopherVR/ooxml/commit/856a0e11344265832906831b5eaa236a5c4f1e80))
- **visio:** Delete local lines and honor endpoint locks ([92e9a2b](https://github.com/ChristopherVR/ooxml/commit/92e9a2b5be3890d97706e9660a1a867c4596cbbd))
- **docx:** Record inline object formatting in shared history ([5de353d](https://github.com/ChristopherVR/ooxml/commit/5de353df2cf0b61b921dd2fef0141485292db1d8))
- **xlsx:** Add native named gradient preset gallery ([47ec692](https://github.com/ChristopherVR/ooxml/commit/47ec69208803df71d035ba191653134ec475ff26))
- **docx:** Preserve hard-break formatting and shared history ([a4dfbc4](https://github.com/ChristopherVR/ooxml/commit/a4dfbc40088ad577195695092149bdd195d798f2))
- **visio:** Resize native local lines through the width cell ([cdb9b5f](https://github.com/ChristopherVR/ooxml/commit/cdb9b5f5e2f393de2e740489920e70bdc820f1c2))
- **docx:** Share font commands across text and inline objects ([469c0d4](https://github.com/ChristopherVR/ooxml/commit/469c0d4b8f9d3a43dbcb2ef907ce472c2ba8e5ad))
- **visio:** Edit native local line endpoints ([3822b31](https://github.com/ChristopherVR/ooxml/commit/3822b31f8a4a7b08945772200448ac2b296c1d02))
- **xlsx:** Add rectangular gradient geometry controls ([e10c21a](https://github.com/ChristopherVR/ooxml/commit/e10c21a08bf6fdc3238504d7434db3f0b2a8b68f))
- **visio:** Drag local line endpoints on the canvas ([f68d353](https://github.com/ChristopherVR/ooxml/commit/f68d35354731f13c283032d81d2d11aec9c4b783))
- **docx:** Merge independent inline properties in yjs ([988a721](https://github.com/ChristopherVR/ooxml/commit/988a721111607e6588b628de48745e5bfa1cef6b))
- **docx:** Preserve inline hyperlinks through shared commands ([d1e7bf0](https://github.com/ChristopherVR/ooxml/commit/d1e7bf05f53d7b84fa2b7da3aec4ea006f629b8f))
- **xlsx:** Author radial and path fills on chart series ([2d3652a](https://github.com/ChristopherVR/ooxml/commit/2d3652ad10b2422302dbe457bb6899f2e56cb7bb))
- **visio:** Create straight lines through shared drawing tools ([f67c10f](https://github.com/ChristopherVR/ooxml/commit/f67c10f3032f03e4c4b5b01f1caafe0395bb7af6))
- **docx:** Share independent inline comment anchors ([4397b4b](https://github.com/ChristopherVR/ooxml/commit/4397b4bf5629a7a9da21a34b286f01d2b0853136))
- **ui:** Refine shared files commands and sorting ([9372d61](https://github.com/ChristopherVR/ooxml/commit/9372d61fecf826888d184a48d3f3f1c063328174))
- **xlsx:** Format chart and plot background fills ([9237f7f](https://github.com/ChristopherVR/ooxml/commit/9237f7f2ec5851088a28d2af5ca82d02806f5438))
- **visio:** Create and resize native ellipses with shared logic ([6c4d008](https://github.com/ChristopherVR/ooxml/commit/6c4d00839469577dfff31a61e27150c7bd281c53))
- **xlsx:** Format and paint chart title and legend fills ([4255dcd](https://github.com/ChristopherVR/ooxml/commit/4255dcdee2fbf4c62ea9260ffcf3a9856ebb859b))
- **visio:** Rotate local shapes through shared editing ([c68e4f4](https://github.com/ChristopherVR/ooxml/commit/c68e4f471d9fdd2927bdb47a13c95b78c0bd706e))
- **visio:** Rotate shapes with shared pointer geometry ([407fa61](https://github.com/ChristopherVR/ooxml/commit/407fa614c7f919052d44d9e31f7abfbcfe6df50d))
- **visio:** Render live rotation previews through shared svg ([87c3957](https://github.com/ChristopherVR/ooxml/commit/87c3957b5967466db44cbc95b08f5cfff21d81a7))
- **visio:** Share native quarter-turn command preparation ([c342e79](https://github.com/ChristopherVR/ooxml/commit/c342e79b82930797a7bf3a16b89a3bbe86d0128e))
- **xlsx:** Render and preserve mixed chart title text ([4f3f87e](https://github.com/ChristopherVR/ooxml/commit/4f3f87ea6eff2802393f24448a1b48931282d012))
- **visio:** Flip local shapes through shared geometry edits ([cffd415](https://github.com/ChristopherVR/ooxml/commit/cffd415a9fd7a8866f3f07dae027850dccb17c82))
- **geometry:** Support proven visio flip formulas ([f4d411d](https://github.com/ChristopherVR/ooxml/commit/f4d411d1fc8b9c7fd6876f581e25c7aa979ed563))
- **xlsx:** Render and preserve chart title paragraph spacing ([4f0d619](https://github.com/ChristopherVR/ooxml/commit/4f0d6198d90ab3befbfa6b9806965f01492bce45))
- **geometry:** Reuse source proof for visio rotation ([5f90540](https://github.com/ChristopherVR/ooxml/commit/5f905400b9e364e7061c1d30d6b6a6318023df25))
- **xlsx:** Wrap chart titles with shared text flow ([14a33ed](https://github.com/ChristopherVR/ooxml/commit/14a33ed2ee58f8469e5d24a0a36923a3922f23c4))
- **docx:** Render native hexadecimal list labels ([a7cc8aa](https://github.com/ChristopherVR/ooxml/commit/a7cc8aac044b2ebc24294d1df6c3ae7d7893a406))
- **geometry:** Support proven local visio group rotation ([cd7e429](https://github.com/ChristopherVR/ooxml/commit/cd7e429a21f0e0d986ce2d6b6e6c0cced1afd1e8))

### Bug Fixes

- **visio:** Project oblique stroke gradients in physical bounds ([2a05f37](https://github.com/ChristopherVR/ooxml/commit/2a05f37fb9e7e2e7683d0566a2831cc0122360cf))
- **visio:** Project saved oblique fills through physical bounds ([938ceae](https://github.com/ChristopherVR/ooxml/commit/938ceae0aaa1a7db365f577f36550863757f3f8f))
- **visio:** Render gradients on height-zero line shapes ([2980419](https://github.com/ChristopherVR/ooxml/commit/2980419d1b67a0cf8fd00d4b1657fdb5a2aa89a4))
- **chart:** Match native scaled linear gradient paint ([8bd1171](https://github.com/ChristopherVR/ooxml/commit/8bd1171809210e886f9a459a5d634b2109ad06e9))
- **chart:** Paint native rectangular path gradients ([af81015](https://github.com/ChristopherVR/ooxml/commit/af81015bca6823dc505c26c006b2a99eb2e85c8f))
- **xlsx:** Paint native circular chart backgrounds ([e2bddbf](https://github.com/ChristopherVR/ooxml/commit/e2bddbfdafdfe31792ec9f9e6e5002350e5d2f4f))
- **docx:** Locate imported inline comment anchors ([7ecbe15](https://github.com/ChristopherVR/ooxml/commit/7ecbe15f2e9b25401316579ad35e855b5add6b90))
- **xlsx:** Preserve chart axis visibility on export ([da056bb](https://github.com/ChristopherVR/ooxml/commit/da056bb9ebbc70561d63b1dc9e1f558997c0f946))
- **xlsx:** Preserve direct chart fills on export ([c3b3491](https://github.com/ChristopherVR/ooxml/commit/c3b3491a109720a2e38599b3b5272e9d84964309))
- **visio:** Preserve drawn line endpoints beyond paper edges ([6cc3708](https://github.com/ChristopherVR/ooxml/commit/6cc37087579742326cacec4b8b670b869c1ad48f))
- **docx:** Anchor comments to complete complex fields ([065cb5c](https://github.com/ChristopherVR/ooxml/commit/065cb5c1c8554e9cdbe7b61a807d9efff1ffc2de))
- **visio:** Apply native drawing defaults to new rectangles ([13d6830](https://github.com/ChristopherVR/ooxml/commit/13d6830d08e9022e4d109777063b9de77b686a7b))
- **docx:** Undo comment records with their anchors ([c736fab](https://github.com/ChristopherVR/ooxml/commit/c736fabf6d76c7e5cf87f137745e7dc1ea21bdba))
- **docx:** Retain body edits during yjs settings updates ([62d3fbd](https://github.com/ChristopherVR/ooxml/commit/62d3fbd3a5b852cb78619f3006ec982e5bbc4230))
- **docx:** Retain complete simple field comment scopes ([30500ef](https://github.com/ChristopherVR/ooxml/commit/30500efc737d69b920530893bf4de24b629b1dd9))
- **visio:** Preserve drawn boxes beyond scaled paper edges ([0048416](https://github.com/ChristopherVR/ooxml/commit/0048416f0cca19f7d3888e4c71c1d1d09583792e))
- **docx:** Retain adjacent simple field boundaries ([9303f68](https://github.com/ChristopherVR/ooxml/commit/9303f68aab372012d833669aa4eb45ceffba7726))
- **docx:** Copy field results as formatted literal text ([797db1b](https://github.com/ChristopherVR/ooxml/commit/797db1ba8f8942b2b364833e6a065504486ceaac))
- **pptx:** Copy owned package parts when duplicating slides ([6940f93](https://github.com/ChristopherVR/ooxml/commit/6940f936cc1f804a498aea941480357ad4236edb))
- **pptx:** Generate complete native 3d chart axes ([6de35d9](https://github.com/ChristopherVR/ooxml/commit/6de35d96c68b4c7a6118b7bcb2a9ac27fa7f3ecc))
- **pptx:** Write text properties before paragraph content ([a5fe6e7](https://github.com/ChristopherVR/ooxml/commit/a5fe6e78fe4889804f4a553dcbf4ce4a1c6c92e4))
- **docx:** Retain simple fields during result replacements ([908c45e](https://github.com/ChristopherVR/ooxml/commit/908c45ea9da8bf6ca75b7a4faefab87db44711d4))
- **xlsx:** Preserve native built-in chart text defaults ([f3b9335](https://github.com/ChristopherVR/ooxml/commit/f3b93358bc0fd123c1eb83cfba9237e183ae31e6))
- **docx:** Preserve empty fields through deletion and review ([e3c06a7](https://github.com/ChristopherVR/ooxml/commit/e3c06a73632b21645ff6553ed85d5426bfe49e53))
- **docx:** Share field-aware deletion across clipboard paths ([408ecb8](https://github.com/ChristopherVR/ooxml/commit/408ecb8a12549b953777c3037074280110ddd017))
- **xlsx:** Inherit and preserve chart text formatting ([b292d16](https://github.com/ChristopherVR/ooxml/commit/b292d167b07c6cebaa9168f7a01ab113135d3857))
- **visio:** Preserve protected angles during flips ([48c9156](https://github.com/ChristopherVR/ooxml/commit/48c91568f14905441b152cefaea3b8486f99f86f))
- **xlsx:** Measure chart title and legend text in the browser ([e74cf9e](https://github.com/ChristopherVR/ooxml/commit/e74cf9e85fec51ee29fee5c2ad9f892c38a1c12f))
- **visio:** Retain guarded flip flags in native transforms ([ed7c987](https://github.com/ChristopherVR/ooxml/commit/ed7c98774e3e30292348c536b222e89c64bb408b))
- **xlsx:** Align chart title lines with measured font boxes ([8499a58](https://github.com/ChristopherVR/ooxml/commit/8499a584ea11a03cb25517f3d6dad3b16104b375))
- **ui:** Preserve feedback and history for blocked visio flips ([9feb751](https://github.com/ChristopherVR/ooxml/commit/9feb75113d0e0d3f01bf509bbe55d08ee46af7ce))
- **docx:** Remove incomplete field structure from clipboard ([1539bbc](https://github.com/ChristopherVR/ooxml/commit/1539bbc9a136a904aad1e3b73f59834ac195ccd8))
- **docx:** Preserve explicitly empty simple field caches ([a96867f](https://github.com/ChristopherVR/ooxml/commit/a96867f4d784d723812a5e2cf13a1eec8b343acf))
- **docx:** Preserve fields when deleting final graphemes ([8288b60](https://github.com/ChristopherVR/ooxml/commit/8288b605b3eb4358cc803ea05457946443174f6f))
- **docx:** Retain nested field result metadata ([768a5b5](https://github.com/ChristopherVR/ooxml/commit/768a5b580e814d7884211987fffadc3cf4353286))
- **docx:** Resolve logical alignment after direction overrides ([2cc0ae5](https://github.com/ChristopherVR/ooxml/commit/2cc0ae57f42a503b39c9b60cd5c63d8ddd901929))
- **docx:** Decode packed table look flags ([dbef394](https://github.com/ChristopherVR/ooxml/commit/dbef3940b521a5b6f37c40573e9b1528aba9d088))
- **docx:** Preserve field results across story paragraphs ([3b0cd9c](https://github.com/ChristopherVR/ooxml/commit/3b0cd9c2a526ea645cb7dfff56244b220c35549e))
- **docx:** Honor explicit off header and footer flags ([6fda7a3](https://github.com/ChristopherVR/ooxml/commit/6fda7a38d34343730821ebb8f81a4232f02fef44))
- **docx:** Project copied field result objects as literals ([dff5d16](https://github.com/ChristopherVR/ooxml/commit/dff5d168240dac773478dba6bc86dd3758c94a03))
- **docx:** Follow word numbering override restart rules ([a5f4daf](https://github.com/ChristopherVR/ooxml/commit/a5f4daf04f62b6ea81682c65ae9f975a766db3c8))
- **ci:** Exclude core test support from published declarations ([11666e6](https://github.com/ChristopherVR/ooxml/commit/11666e65e2f9dc9f02f31add14fea70c8e29a51c))
- **docx:** Preserve and resolve omitted numbering starts ([cde7d37](https://github.com/ChristopherVR/ooxml/commit/cde7d37fac28063ef233550feed3786bc1eadcd8))
- **ci:** Clear lint errors in chart and drawing checks ([f331e67](https://github.com/ChristopherVR/ooxml/commit/f331e670ca9c52a76e048648e55d0660d925f7c4))
- **pptx:** Preserve rectangular chart gradient paths ([27c6ddb](https://github.com/ChristopherVR/ooxml/commit/27c6ddbf0b123266a67c794b4bbaa0b7c0d062ef))

### Performance

- **pptx:** Share the engine and load metafile conversion lazily ([e00b1d7](https://github.com/ChristopherVR/ooxml/commit/e00b1d748b9adb79dac8579f67db24e75f0a7fe2))

### Testing

- **visio:** Measure rotated gradients in native raster frames ([e47981c](https://github.com/ChristopherVR/ooxml/commit/e47981c88dfb7d2c689c82e2c7c99d9232bc29c9))
- **visio:** Capture native line translation formulas ([79c274d](https://github.com/ChristopherVR/ooxml/commit/79c274d7ccd6c263a50ad464737739368de9ca62))
- **xlsx:** Measure native linear gradient paint profiles ([ccc4ceb](https://github.com/ChristopherVR/ooxml/commit/ccc4cebc6408a47f73e85ce95262ebe61973deda))
- **visio:** Verify endpoint edits across native drawing scales ([6f02467](https://github.com/ChristopherVR/ooxml/commit/6f02467063663351dbd73d84d125d9571e8dbf11))
- **visio:** Verify native endpoint gradient paint after saving ([be42b4d](https://github.com/ChristopherVR/ooxml/commit/be42b4d75e80266c63fa9e34ec46d42b7de50f43))
- **visio:** Verify native gradient paint after endpoint gestures ([c5d868d](https://github.com/ChristopherVR/ooxml/commit/c5d868dbcc432a2c219fd210a8d8c0355e17e039))
- **visio:** Record native endpoints after width overrides ([c699b54](https://github.com/ChristopherVR/ooxml/commit/c699b549a2fc4d7cb1fa57b257cf5efc1a919bb1))
- **visio:** Remove unused group rotation import ([906e7ef](https://github.com/ChristopherVR/ooxml/commit/906e7efa554bc964242ac441803a257c2ffb97e7))

## [0.24.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.24.0) - 2026-10-07

### Features

- **teams:** Add embedded content previews ([c127224](https://github.com/ChristopherVR/ooxml/commit/c127224861720dd2d37e24390f940e642588b559))
- **collab:** Add recovery actions and fix provider sync state ([828e686](https://github.com/ChristopherVR/ooxml/commit/828e6862c086f33a5d62025618cfd5f9d5fc3ce1))
- **xlsx:** Calculate native-compatible amorlinc depreciation ([d86855d](https://github.com/ChristopherVR/ooxml/commit/d86855dc7cfac049c5012306a32e7ed0750cc8e9))
- **xlsx:** Repeat copied blocks across selected paste ranges ([ac0ce3d](https://github.com/ChristopherVR/ooxml/commit/ac0ce3dd50810162fb71b285ecd1cf3e90f3138a))
- **teams:** Add shared tabs and workbook save copies ([35d637a](https://github.com/ChristopherVR/ooxml/commit/35d637acf7cebeb1453d02bd4ac792690b5ae2c0))
- **visio:** Render native-sized open arrowheads ([aca53b5](https://github.com/ChristopherVR/ooxml/commit/aca53b5ab43e771b39ed3d4f2b07adc6163a1c7f))
- **visio:** Render native curved open arrowheads ([4576cf7](https://github.com/ChristopherVR/ooxml/commit/4576cf75cef7b031ae3b44b82b0ffc85ed8a7272))
- **xlsx:** Support combined paste special options ([725d97e](https://github.com/ChristopherVR/ooxml/commit/725d97e0dd0e3759813dead0a2cd12ee0f99ee35))
- **xlsx:** Support whole-axis and relative r1c1 references ([30186f7](https://github.com/ChristopherVR/ooxml/commit/30186f70e030246fc8c8110581acad2fbc132f01))
- **teams:** Create and upload channel workbooks ([caa8442](https://github.com/ChristopherVR/ooxml/commit/caa8442b4f76171c9a763999e44e58dec545ebe8))
- **visio:** Match native filled arrows on straight connectors ([e4a4c57](https://github.com/ChristopherVR/ooxml/commit/e4a4c57973c025cb79764d4cb41fac152c69bc8e))
- **xlsx:** Implement native paste arithmetic operations ([bc9f9ef](https://github.com/ChristopherVR/ooxml/commit/bc9f9efa06b439fd1a216d5de9040f0c19aae24d))
- **xlsx:** Support all except borders paste ([025bf20](https://github.com/ChristopherVR/ooxml/commit/025bf20f7f85140186c766006a4db25880828fda))
- **xlsx:** Implement column widths paste ([03cfd50](https://github.com/ChristopherVR/ooxml/commit/03cfd5047fcbcf8500e0662b6bab3b432b1f5d03))
- **pptx:** Migrate shared renderer and editing into core and ui ([ba4cd0d](https://github.com/ChristopherVR/ooxml/commit/ba4cd0dc64707ed32d4386c14b80b0ad8a50300a))
- **xlsx:** Paste notes and validation rules ([eb51374](https://github.com/ChristopherVR/ooxml/commit/eb51374e6d7ed77a057bcc3274d7ef0bd6b936ee))
- **teams:** Cancel file transfers and report batch progress ([9147775](https://github.com/ChristopherVR/ooxml/commit/9147775d34bc2018fd56d7c039c8762c6fa5bf7f))
- **visio:** Insert source-backed pages with native reopen checks ([d6ccef6](https://github.com/ChristopherVR/ooxml/commit/d6ccef697508fe11e8ef79bc12e1f70f8a211bd1))
- **xlsx:** Preserve hyperlinks through clipboard operations ([1b7b5cc](https://github.com/ChristopherVR/ooxml/commit/1b7b5cc90a9b4863b5d150c8cf965f2e5c543cd6))
- **collab:** Support raw binary asset payloads ([c3e4dd3](https://github.com/ChristopherVR/ooxml/commit/c3e4dd343c65f15335dbee48d34c0c5524084b36))
- **docx:** Add shared Yjs editor collaboration ([af0ec8e](https://github.com/ChristopherVR/ooxml/commit/af0ec8e5a7d47a31433f1c33943de9ae51144b61))
- **visio:** Reorder pages with stable selection and history ([935f3cb](https://github.com/ChristopherVR/ooxml/commit/935f3cbe213c83f6ae44730dc7ff01119dfdf561))
- **docx:** Flow continuous sections on a shared page ([1909ef3](https://github.com/ChristopherVR/ooxml/commit/1909ef3b5e4935bd8ff9bbba63b83b191efff92f))
- **teams:** Render markdown tables and task lists ([d3e9827](https://github.com/ChristopherVR/ooxml/commit/d3e9827b562cb7c5824361080468484ce20b1bf4))
- **docx:** Balance columns before continuous section breaks ([b0343f4](https://github.com/ChristopherVR/ooxml/commit/b0343f441fbaa6b211b02a712ad1c81ab983ed29))
- **visio:** Refresh numeric page caches after page edits ([48ae105](https://github.com/ChristopherVR/ooxml/commit/48ae10578221707cefcf9e42c1b0596b500a424a))
- **xlsx:** Preserve conditional formats through clipboard operations ([91a856a](https://github.com/ChristopherVR/ooxml/commit/91a856ae3137b960472d0df713ddb95258c85af7))
- **teams:** Add focused channel thread conversations ([e260cca](https://github.com/ChristopherVR/ooxml/commit/e260ccac17474e7325546f71f06fab74e9474e80))
- **visio:** Rename pages with references and shared dialog ([a3154d0](https://github.com/ChristopherVR/ooxml/commit/a3154d0045a39c89c9d8f77020fb06ba0e393956))
- **teams:** Add personal followed thread navigation ([e19b0c1](https://github.com/ChristopherVR/ooxml/commit/e19b0c1d466c661d28c0d59fdb5dfbe50d95fc92))
- **xlsx:** Preserve linked data-bar settings during paste ([cc3bacc](https://github.com/ChristopherVR/ooxml/commit/cc3bacc1b7bb0a50bad494a5fafc63d61855a042))
- **teams:** Track unread followed thread activity ([711fed5](https://github.com/ChristopherVR/ooxml/commit/711fed5ba0e4fb5b29112e3aa65243a3d03eca11))
- **teams:** Automatically follow authored threads ([80b1f85](https://github.com/ChristopherVR/ooxml/commit/80b1f85459a9d5b653ac587702235adef02eed86))
- **xlsx:** Render linked data-bar appearance settings ([859552f](https://github.com/ChristopherVR/ooxml/commit/859552fb68dc3be9a2f84fde914f17f8c72a7078))
- **visio:** Delete pages with native cache and background handling ([e536c35](https://github.com/ChristopherVR/ooxml/commit/e536c3553ad87ccc4e35a1d2212ab65bb22e821f))
- **docx:** Synchronize comment threads through Yjs ([817c1cc](https://github.com/ChristopherVR/ooxml/commit/817c1ccbe3116aedb41cd4b41013ed8fff3064a2))
- **docx:** Balance unequal columns before continuous breaks ([af193f3](https://github.com/ChristopherVR/ooxml/commit/af193f3a3fc9650c6dff3ba5d43f4b0f027c2387))
- **pptx:** Move snapshots and cached drawing bounds into core ([f13d837](https://github.com/ChristopherVR/ooxml/commit/f13d83743ce937b5b8c5c66d0abc130d78da8dbb))
- **teams:** Preserve personal message drafts across views ([3287056](https://github.com/ChristopherVR/ooxml/commit/328705692aad1cd99a9427a0823564d703e33011))
- **xlsx:** Calculate data-bar axes and signed lengths ([42cc6e7](https://github.com/ChristopherVR/ooxml/commit/42cc6e777d77c55318105d7cf51f6b730e855e43))
- **docx:** Balance kept table rows before continuous breaks ([c9926dc](https://github.com/ChristopherVR/ooxml/commit/c9926dcb054e7e23c5b3dc2ed7866e02a326c5fc))
- **docx:** Balance split rows and repeated table headers ([d5a5cd7](https://github.com/ChristopherVR/ooxml/commit/d5a5cd73f739ea57cff5645a517725a04b17a47e))
- **teams:** Recover and cancel chat attachment transfers ([36332c2](https://github.com/ChristopherVR/ooxml/commit/36332c23480f95d87a093d3cde906ff405ff8019))
- **xlsx:** Honor advanced data-bar length percentages ([645b3b6](https://github.com/ChristopherVR/ooxml/commit/645b3b61f24d79e988e7f062c9a5bf664ba0d6da))
- **docx:** Synchronize track changes recording ([2e49393](https://github.com/ChristopherVR/ooxml/commit/2e493931f821785829127c69cd133b9b360db680))
- **visio:** Apply native layer colors and classic linear fills ([72743c2](https://github.com/ChristopherVR/ooxml/commit/72743c20f450be8c3b9c3ed9fe2741dd554a3f89))
- **docx:** Share revision recording and resolution ([26c54cd](https://github.com/ChristopherVR/ooxml/commit/26c54cd5db2c8ed69547540ed4448c979357cde4))
- **xlsx:** Reuse shared chart gallery and edit grouping ([9dc95e9](https://github.com/ChristopherVR/ooxml/commit/9dc95e9f5797ba62f0ce0cf929dbd88a941ad2ac))
- **teams:** Organize settings and save personal appearance ([c31c15c](https://github.com/ChristopherVR/ooxml/commit/c31c15c8e7e7ef99b99ef8757dcafd491316aef2))
- **visio:** Render native hatch fill tiles ([1bf7486](https://github.com/ChristopherVR/ooxml/commit/1bf7486161cb286f15ec0775bae7aa1cad1124d8))
- **docx:** Restore prior run properties on revision rejection ([9427440](https://github.com/ChristopherVR/ooxml/commit/94274409912976a358179ee79a16e3c5da9f88dc))
- **chart:** Share Office chart color palettes ([bd436dd](https://github.com/ChristopherVR/ooxml/commit/bd436dd9dc392805f84a2c483c67f09e424b2e5d))
- **docx:** Resolve imported formatting in shared review commands ([5ced959](https://github.com/ChristopherVR/ooxml/commit/5ced9591c6687df7e4c1d9773eedd855212bb328))
- **teams:** Save chat density and flush posts before navigation ([fb4284a](https://github.com/ChristopherVR/ooxml/commit/fb4284a237f54ea03c498bbff2854742122cceb5))
- **docx:** Restore prior paragraph formatting on rejection ([4612ec0](https://github.com/ChristopherVR/ooxml/commit/4612ec06e7a5e5fa70cefb51e285a8113da5e5a0))
- **docx:** Resolve paragraph formatting in shared review commands ([0221310](https://github.com/ChristopherVR/ooxml/commit/02213106c5aa9d17fb48c2b247032b15b2ccaf1d))
- **visio:** Preserve page hatch orientation and tile phase ([8b13665](https://github.com/ChristopherVR/ooxml/commit/8b13665ad715f703a983938b47c6b82ba87a6aee))
- **docx:** Resolve revisions across document stories ([3f512c0](https://github.com/ChristopherVR/ooxml/commit/3f512c04f7b8021e616a78b3662f9f518ae72691))
- **xlsx:** Add shared Change Colors gallery and native palette edits ([c0e42f0](https://github.com/ChristopherVR/ooxml/commit/c0e42f0b611371ffef7334fa950db5ce9a98cbdd))
- **docx:** Preserve script-specific fonts through tracked edits ([a698c3a](https://github.com/ChristopherVR/ooxml/commit/a698c3a85e60d6c0bf554ec2eb10d16096caee98))
- **visio:** Render native classic radial fills ([e26a6f5](https://github.com/ChristopherVR/ooxml/commit/e26a6f5e7464f3f37b940e36137e13531be55c7b))
- **docx:** Preserve overlapping text and formatting revisions ([88582ed](https://github.com/ChristopherVR/ooxml/commit/88582ed132cd20ef1620f1b3c59904e8650eb34c))
- **visio:** Render native classic region gradients ([92b9251](https://github.com/ChristopherVR/ooxml/commit/92b92518ac72d67630cc961882a0eb64349f4aa5))
- **chart:** Share native chart style definitions ([f8a6c9e](https://github.com/ChristopherVR/ooxml/commit/f8a6c9eecc12432d91de025b355f8ab1e1e1a673))
- **visio:** Normalize native saved vertical gradients ([326a7c4](https://github.com/ChristopherVR/ooxml/commit/326a7c4ab42a5740e4cd0f819233b27295254b46))
- **docx:** Retain opaque run properties through tracked text splits ([52d5e2a](https://github.com/ChristopherVR/ooxml/commit/52d5e2a80770f4e6de7f567ab15d7a7890c719bf))
- **visio:** Render saved oblique gradients in bounding boxes ([7194727](https://github.com/ChristopherVR/ooxml/commit/71947272d8d617a2c6ee21c6e76cda9861492c91))
- **xlsx:** Render imported native chart appearance ([c14f42d](https://github.com/ChristopherVR/ooxml/commit/c14f42d99db1aad93ff522a4436aab29606d52d6))
- **docx:** Record run formatting in shared track changes ([6536756](https://github.com/ChristopherVR/ooxml/commit/653675636cfab8f927f76f9fb242d83f9eba5558))
- **docx:** Honor formatting and move recording preferences ([98cb8e3](https://github.com/ChristopherVR/ooxml/commit/98cb8e365a792352a2123a52d57ad6fc5bdcfb1a))
- **teams:** Connect shared tabs to channel conversations ([9797022](https://github.com/ChristopherVR/ooxml/commit/9797022a4fb908b6ef1df57e29901eb53d9cc5ac))
- **visio:** Normalize saved radial fill presets ([9e8a56c](https://github.com/ChristopherVR/ooxml/commit/9e8a56c14b9f7f7a4fbc84448d657e75286c5bd3))
- **visio:** Reuse classic paint for saved rectangular gradients ([a85cb5c](https://github.com/ChristopherVR/ooxml/commit/a85cb5c72c45e29a027c53f0799598b562326024))
- **xlsx:** Preserve and render native chart series gradients ([50a9288](https://github.com/ChristopherVR/ooxml/commit/50a928804960c1ab373498a78ef3aab66ff5fbca))
- **docx:** Retain paragraph property bases through review edits ([af2b24c](https://github.com/ChristopherVR/ooxml/commit/af2b24cfca36df8da11de71d9b6a62f0a76ba0de))
- **docx:** Record paragraph formatting in shared track changes ([bddb5f9](https://github.com/ChristopherVR/ooxml/commit/bddb5f9f91a9555121b5a3361721caabf10cf800))
- **xlsx:** Render imported native chart shadows ([ab83de0](https://github.com/ChristopherVR/ooxml/commit/ab83de0bc39002955cf915922d4b027f13da760e))
- **docx:** Expose shared review recording preferences in a dialog ([ea73e60](https://github.com/ChristopherVR/ooxml/commit/ea73e603f0f791c183101c2b7be8e4347c066f1a))
- **teams:** Create channels through an in-app dialog ([65bc42f](https://github.com/ChristopherVR/ooxml/commit/65bc42fc7d5214784222e20db655c8cf872f1c39))
- **xlsx:** Honor native chart gap width and overlap ([42b7d63](https://github.com/ChristopherVR/ooxml/commit/42b7d63d9bd025ca0113b6f84c9f22ea37a986ab))
- **docx:** Project prior paragraph formatting in original review ([c7260b8](https://github.com/ChristopherVR/ooxml/commit/c7260b8d5330a7e1a8e0e851674b44bce5ce85bd))
- **xlsx:** Add docked chart series spacing controls ([19ef348](https://github.com/ChristopherVR/ooxml/commit/19ef348e76d5046170edd9e50bb496dbd094207f))
- **docx:** Project prior formatting in original print layout ([582b4da](https://github.com/ChristopherVR/ooxml/commit/582b4da5fdeadcbe1d50845e20055905be6edd56))
- **docx:** Honor review text visibility in paginated layout ([7b3fe73](https://github.com/ChristopherVR/ooxml/commit/7b3fe735269caa92795129b66caa8aa748f32c65))
- **xlsx:** Edit individual chart series fills ([94c1f0f](https://github.com/ChristopherVR/ooxml/commit/94c1f0f820d6c01b055f5c37b4c63a740fa56ea1))
- **xlsx:** Add solid chart fill transparency controls ([60f5c51](https://github.com/ChristopherVR/ooxml/commit/60f5c51fcc46e8edd48d0a25c9189113d7e799b1))
- **visio:** Render saved path fills with shared gradient paints ([e0b7ee9](https://github.com/ChristopherVR/ooxml/commit/e0b7ee9953329306029d2d584562267fdd59222e))

### Bug Fixes

- **visio:** Match native short connector rounding ([862a717](https://github.com/ChristopherVR/ooxml/commit/862a71733d7b2015589ea25df07c6a9a4e2afc49))
- **docx:** Honor contiguous table header rows ([2a838e8](https://github.com/ChristopherVR/ooxml/commit/2a838e8868b5479748162fc7b510e2b80418f388))
- **xlsx:** Preserve copied blanks and repeat directional fills ([6fc8f8d](https://github.com/ChristopherVR/ooxml/commit/6fc8f8df2275936c3c62ee6ea8317a9b463e5848))
- **xlsx:** Find trailing blanks in lookup reference ranges ([41dfd46](https://github.com/ChristopherVR/ooxml/commit/41dfd46cbaf6752cc13030feff0bb547e5e70f0d))
- **xlsx:** Reject scalar classic lookup arrays ([93950e2](https://github.com/ChristopherVR/ooxml/commit/93950e259c045c795836bf885a02c245d24745e6))
- **xlsx:** Match native fractional declining depreciation ([fd96914](https://github.com/ChristopherVR/ooxml/commit/fd9691400a7c69ec4be3c5e9dc53f7cde889742a))
- **xlsx:** Order mixed types in approximate lookups ([c666f2e](https://github.com/ChristopherVR/ooxml/commit/c666f2ee933be0b0be83a0ef4e3e094c1620fe61))
- **xlsx:** Match binary lookup duplicates and blank tails ([9a65bc9](https://github.com/ChristopherVR/ooxml/commit/9a65bc969e0a08a0df344936c5564ea1eb2dc027))
- **xlsx:** Distinguish omitted lookup search modes from blanks ([4756dbd](https://github.com/ChristopherVR/ooxml/commit/4756dbd1f753457b6dc030c0e05fc6d8242c744b))
- **xlsx:** Honor native reference argument omission rules ([8323315](https://github.com/ChristopherVR/ooxml/commit/8323315715c5782189c526f638b81ded288ef6c6))
- **xlsx:** Distinguish omitted offset dimensions from blank cells ([e198528](https://github.com/ChristopherVR/ooxml/commit/e1985287106ebebf08326aa39963137f023bd782))
- **xlsx:** Copy cells in every ribbon fill direction ([02adfb6](https://github.com/ChristopherVR/ooxml/commit/02adfb64a83f9149c5283dc81ca3d0c75ce0386f))
- **visio:** Match native short end-arrow stems ([3219c3f](https://github.com/ChristopherVR/ooxml/commit/3219c3fb03b21c4d1645d0e02887c8d6c7e0812b))
- **pptx:** Wrap text in static svg exports ([ece906e](https://github.com/ChristopherVR/ooxml/commit/ece906e50e8e19d41b062453ed0f898ea18abf77))
- **visio:** Normalize drawing scales to physical page inches ([0c320b5](https://github.com/ChristopherVR/ooxml/commit/0c320b50d6edda5ce6d9a7ccba4e1c300a06833b))
- **visio:** Preserve independent font lookups during edits ([6e27506](https://github.com/ChristopherVR/ooxml/commit/6e27506e999c1ad660203e19f15583b6375af4e4))
- **ci:** Resolve core PowerPoint self imports from source ([49f7f53](https://github.com/ChristopherVR/ooxml/commit/49f7f5326aa375a5078cc6ef7f600f6793e9195c))
- **pptx:** Preserve rich data label formatting when saving ([0cc1c69](https://github.com/ChristopherVR/ooxml/commit/0cc1c694ff9df5c5b88ce165f1d5602e29dd0da0))
- **docx:** Retain page field restarts across continuous sections ([04cce34](https://github.com/ChristopherVR/ooxml/commit/04cce34d7d6ce56deffffb05f124169e207344bb))
- **docx:** Retain concurrent overlapping comment anchors ([b131720](https://github.com/ChristopherVR/ooxml/commit/b131720f41a19dc4f4ba1145a857bd8e428b48f6))
- **docx:** Prevent stalled flow for oversized table lines ([63534e4](https://github.com/ChristopherVR/ooxml/commit/63534e4bb1fc41392b14451c2c44268aa40797a7))
- **docx:** Export linked moves that native word can open ([3fda2d2](https://github.com/ChristopherVR/ooxml/commit/3fda2d2d9fe2af970aff28c76fdb96089db637a2))
- **docx:** Timestamp recorded text revisions ([d657580](https://github.com/ChristopherVR/ooxml/commit/d6575805a22a7e02172aab674299e2e43953474a))
- **docx:** Preserve tracked run formatting through text edits ([ecfde3c](https://github.com/ChristopherVR/ooxml/commit/ecfde3c526ce16a41246f1ec26b22fe0a1921463))
- **ci:** Remove unsafe optional assertions from revision tests ([db594cb](https://github.com/ChristopherVR/ooxml/commit/db594cbe002c8b6a7ca1a99a7060c30fd24575a8))
- **docx:** Preserve paragraph revision snapshots through text edits ([30d586d](https://github.com/ChristopherVR/ooxml/commit/30d586d1893090538aa45dfe8bc1f42652638071))
- **docx:** Preserve pending revisions when reject all fails ([4f178ac](https://github.com/ChristopherVR/ooxml/commit/4f178ac64fd666e5b66b66c3180db513a9009a9a))
- **pptx:** Resolve chart text fonts across runs and scripts ([6d00580](https://github.com/ChristopherVR/ooxml/commit/6d00580398c698e2cf4140ed2f709883b29f475d))
- **pptx:** Include bullet text runs in paragraph strut sizing ([b10c8cd](https://github.com/ChristopherVR/ooxml/commit/b10c8cd89ae3ed4ee87cf1a38f7892928858bac1))
- **pptx:** Wrap Korean text at word boundaries ([cfa6b1d](https://github.com/ChristopherVR/ooxml/commit/cfa6b1d9d27b43685b6b5e1a6ef7cf7a63a73229))
- **docx:** Honor style page breaks and invalidate cached markers ([64d02c8](https://github.com/ChristopherVR/ooxml/commit/64d02c86d2205380c969fc4be3d06476901f9c65))
- **visio:** Report native gradient raster fidelity gaps ([f30a2e4](https://github.com/ChristopherVR/ooxml/commit/f30a2e42f3f3fe8f815c86cd88dc7ce028ddb0ce))
- **visio:** Reproduce native opaque gradient paint ([d6930d8](https://github.com/ChristopherVR/ooxml/commit/d6930d87fe0a3d8ddced21d66094e6d63776d042))
- **visio:** Remove transparent region fill seams ([562e07e](https://github.com/ChristopherVR/ooxml/commit/562e07e8bf41be7b23e3c27e6166c98af0a2a830))
- **docx:** Preserve and filter inline object revisions ([0125d83](https://github.com/ChristopherVR/ooxml/commit/0125d83a8fe243f663c6867d76e7ffd79390d3cc))

### Refactor

- **pptx:** Move chart grid editing policy into core ([0d8e23f](https://github.com/ChristopherVR/ooxml/commit/0d8e23f8cf62ed11d01d9ab0417df12d23b9b213))
- **docx:** Share comment editing commands in core ([51ad69c](https://github.com/ChristopherVR/ooxml/commit/51ad69ccd3b61e2472bbee40fda65b3eaed43e3c))
- **crypto:** Share Office GUID generation ([7d4ceeb](https://github.com/ChristopherVR/ooxml/commit/7d4ceeb07fcad2f55eef2cba73514f01af7cc2f3))
- **visio:** Use extensionless relative source imports ([2495aa9](https://github.com/ChristopherVR/ooxml/commit/2495aa92d52a0135106695a2a39a72c9f98cf177))
- **docx:** Share mark-to-run formatting conversion ([cba7fb1](https://github.com/ChristopherVR/ooxml/commit/cba7fb1ce7733a3faf6c9e463124ae69a47f6835))
- Use extensionless relative typescript imports ([ef81f39](https://github.com/ChristopherVR/ooxml/commit/ef81f394cd2f275bcc9db87830db24b0adb2ec8b))
- **docx:** Share paragraph attribute conversion ([132ce8b](https://github.com/ChristopherVR/ooxml/commit/132ce8ba237a61bbe2dbc93a0d76f80da17b0c00))

### Testing

- **xlsx:** Record native mixed-type lookup parity cases ([d4394b1](https://github.com/ChristopherVR/ooxml/commit/d4394b1488032cba2133475b553ab354f78db555))
- **xlsx:** Verify wrapped references across save and reload ([2cd5833](https://github.com/ChristopherVR/ooxml/commit/2cd583316ac5cedf438ad622e3440d5bdeeb2d43))
- **visio:** Record broader native gradient fidelity gaps ([4fd1a15](https://github.com/ChristopherVR/ooxml/commit/4fd1a151936827a10acc8b28709bb5803c9d0059))

## [0.23.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.23.0) - 2026-10-07

### Features

- **pptx:** Add PowerPoint's built-in SmartArt layout definitions ([9c6cd97](https://github.com/ChristopherVR/ooxml/commit/9c6cd97ba6276a441aadf0d527d3bdc81fabce5e))
- **pptx:** Apply built-in SmartArt layouts synchronously and save them ([4ddf31c](https://github.com/ChristopherVR/ooxml/commit/4ddf31c5f2f2a1b17e8af411ecd42bee7deaa491))

## [0.22.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.22.1) - 2026-10-06

### Bug Fixes

- **xlsx:** Remove polynomial regexes and harden local scripts ([e08d75a](https://github.com/ChristopherVR/ooxml/commit/e08d75a000f813b6d7a77a58adeccf6c0325e390))

## [0.22.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.22.0) - 2026-10-06

### Features

- **pptx:** Parse chart legend overlay from c:overlay ([dce36c6](https://github.com/ChristopherVR/ooxml/commit/dce36c6134cdaded271b73f541091b37223b6da2))
- **chart:** Move pie, radar, treemap and trendline helpers from pptx viewer ([c08a02b](https://github.com/ChristopherVR/ooxml/commit/c08a02b91b210c0f99c8c2dfbde02c2e1329fc57))
- **color:** Move text contrast and unit rgb helpers from pptx viewer ([2dcc341](https://github.com/ChristopherVR/ooxml/commit/2dcc341bd931610a9e9a8f4e8d53483cffbed8ec))
- **text:** Move tab leader and decimal tab helpers from pptx viewer ([3a5bcf0](https://github.com/ChristopherVR/ooxml/commit/3a5bcf0f4675db3d6831430c37db0c66c6814ef3))
- **geometry:** Move snap guides and align/distribute from pptx viewer ([3400e87](https://github.com/ChristopherVR/ooxml/commit/3400e8776661df9e2148e1be78819b1c12564b79))

### Bug Fixes

- **pptx:** Clear the old layout definition on a SmartArt layout switch ([086e06c](https://github.com/ChristopherVR/ooxml/commit/086e06cc28b0389da820f35b5fd4f482f2312de8))
- **xlsx:** Harden code-scanning findings across areas ([90ee4b3](https://github.com/ChristopherVR/ooxml/commit/90ee4b33e1253f21cd0df299af468d550f85eddc))
- **xlsx:** Use Reflect for dynamic property writes and tighten sanitizers ([b663413](https://github.com/ChristopherVR/ooxml/commit/b66341384d972d73182b06c6b4c706c0462f9364))

### Documentation

- **site:** Rewrite the repository README with hero, suite and quick start ([4c1f004](https://github.com/ChristopherVR/ooxml/commit/4c1f004423c92f043e8987db2c41b114d075c03c))
- Bring the pptx docs and agent guide up to date with the move ([8cc3f5e](https://github.com/ChristopherVR/ooxml/commit/8cc3f5e364232d39d2a2286e25056fd67b594108))

### Dependencies

- **deps:** Align emf-converter on 4.8.21 ([3c2859d](https://github.com/ChristopherVR/ooxml/commit/3c2859d0a43e66666015debaeaa985888727db95))

## [0.21.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.21.2) - 2026-10-06

### Refactor

- Make src/core a workspace package (by @ChristopherVR) ([d5b8d6d](https://github.com/ChristopherVR/ooxml/commit/d5b8d6d91161c9ae631aa84436afb35105ac9517))

## [0.21.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.21.1) - 2026-10-05

### Refactor

- Move ooxml-ui from packages/ui to src/ui (by @ChristopherVR) ([86901f3](https://github.com/ChristopherVR/ooxml/commit/86901f3edaf0d74363d06488bd8f5724be9f807e))
- Move the library into src/core, next to src/ui (by @ChristopherVR) ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Chores

- Merge the release commit into the restructure (by @ChristopherVR) ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## [0.21.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.21.0) - 2026-10-05

### Features

- **chart:** Add the automatic value-axis scale (by @ChristopherVR) ([007f5b7](https://github.com/ChristopherVR/ooxml/commit/007f5b77507f99b8caf837fe0c82ea12d10465d6))
- **chart:** Add histogram and category binning (by @ChristopherVR) ([f3d564c](https://github.com/ChristopherVR/ooxml/commit/f3d564c705dc2f2ab6da4df4dcf590bd0c2df023))
- **pptx:** Add the pptx/ui subpath with the theme colour palette (by @ChristopherVR) ([0b7cde2](https://github.com/ChristopherVR/ooxml/commit/0b7cde28ecacc39bb80fbbebe1e6e9cb84e24634))
- **pptx:** Write chart spacing, axis visibility and area format (by @sedrew) ([5db45d5](https://github.com/ChristopherVR/ooxml/commit/5db45d573f28986acb8116f615ac0807a11afc91))
- **pptx:** Add chart spacing and area options to the chart SDK (by @sedrew) ([0e3e4ed](https://github.com/ChristopherVR/ooxml/commit/0e3e4ed0689e1ddfde5fdf1d0946ea60fb4bfe34))

### Bug Fixes

- **pptx:** Read series line style, keep table cell geometry fractional ([#6](https://github.com/ChristopherVR/ooxml/issues/6)) (by @IHAGI-c) ([f731f59](https://github.com/ChristopherVR/ooxml/commit/f731f59d5fc48c13e2a3032bc1566f10bae917af))
- **pptx:** Write c:scaling children in schema order (by @sedrew) ([a530d5b](https://github.com/ChristopherVR/ooxml/commit/a530d5b3f37badd4e6b12a6e7b387c23f28d84bb))

### Testing

- **pptx:** Cover chart spacing, axis visibility and area format (by @sedrew) ([5b912b7](https://github.com/ChristopherVR/ooxml/commit/5b912b7da0db97c58d56e3d9403a93a52e9408a7))

### Build & CI

- **viewers:** Make the viewers root workspaces with one lockfile (by @ChristopherVR) ([129c615](https://github.com/ChristopherVR/ooxml/commit/129c615fcf49bb15e25b136019be5425f6c36bd1))

### Chores

- **viewers:** Resolve imported viewers against this checkout (by @ChristopherVR) ([fc79891](https://github.com/ChristopherVR/ooxml/commit/fc798917be9668674973df731e56263ab063af4a))

## [0.20.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.20.0) - 2026-10-05

### Features

- **docx:** Move section edits, page setup, unit attrs and case into core (by @ChristopherVR) ([5e668b7](https://github.com/ChristopherVR/ooxml/commit/5e668b767189c06a2d739cd5809099643939ef9e))
- **xlsx:** Move the DOM-free editor logic into core (by @ChristopherVR) ([d6c6be1](https://github.com/ChristopherVR/ooxml/commit/d6c6be13ec5a1aa5826ca810a8a98b020d5c0878))
- **docx:** Move the DOM-free editor modules into core (by @ChristopherVR) ([e3bd270](https://github.com/ChristopherVR/ooxml/commit/e3bd2705501d0d30c715878ff2da87ff407fb961))
- **visio:** Move the DOM-free viewer modules into core (by @ChristopherVR) ([956cb90](https://github.com/ChristopherVR/ooxml/commit/956cb90371477a2e97e9036caf6f7b562d2a598b))

### Testing

- **xlsx:** Give the row-insert timing test headroom on shared runners (by @ChristopherVR) ([9c81002](https://github.com/ChristopherVR/ooxml/commit/9c81002188098eb8ad6230da1f80f339ea1fb8f1))

### Chores

- Lint with oxlint and pin oxfmt (by @ChristopherVR) ([e6e9aad](https://github.com/ChristopherVR/ooxml/commit/e6e9aade4bd74b3587acb80bd341b3e9505caf0b))

## [0.19.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.19.0) - 2026-10-05

### Features

- **docx:** Move column, line spacing and section helpers into core (by @ChristopherVR) ([b3beeb2](https://github.com/ChristopherVR/ooxml/commit/b3beeb2577c4cc6bcefe664f8e59499b124a8651))

## [0.18.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.18.0) - 2026-10-05

### Features

- **xlsx:** Move the formula editor text helpers into core (by @ChristopherVR) ([07e1108](https://github.com/ChristopherVR/ooxml/commit/07e110868a4287f529a87bf1e5147122f76d88df))

### Build & CI

- Add a script that reports dependency state across every repository (by @ChristopherVR) ([4b604ba](https://github.com/ChristopherVR/ooxml/commit/4b604ba58a472444eca8f77b3f0667c8a8f293b7))

## [0.17.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.17.0) - 2026-10-05

### Features

- **xlsx:** Add bond, coupon, discount-security and Treasury bill functions (by @ChristopherVR) ([761673c](https://github.com/ChristopherVR/ooxml/commit/761673c65671f8e802c69289160ace8b95bc76cb))
- **xlsx:** Add VDB, ENCODEURL, REGEXTEST, REGEXEXTRACT and REGEXREPLACE (by @ChristopherVR) ([c2c3eac](https://github.com/ChristopherVR/ooxml/commit/c2c3eacd6bd7f67a2dfa2657d5bb81b6c1a866fa))
- **xlsx:** Support iterative calculation for circular references (by @ChristopherVR) ([25c9307](https://github.com/ChristopherVR/ooxml/commit/25c930726dbbcbc8d692662347be89e786eb8452))

## [0.16.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.16.0) - 2026-10-04

### Features

- **xlsx:** Add F, beta and gamma inverses and the legacy distribution names (by @ChristopherVR) ([7218339](https://github.com/ChristopherVR/ooxml/commit/721833979bb5b9c939e08a29a1694251bb212e70))
- **xlsx:** Add Z.TEST, T.TEST, F.TEST, CHISQ.TEST and PROB (by @ChristopherVR) ([f86c3d9](https://github.com/ChristopherVR/ooxml/commit/f86c3d9cee3bf6d99c99e9d294ee19147fb9255c))
- **xlsx:** Add LINEST, LOGEST, TREND and GROWTH (by @ChristopherVR) ([d61c910](https://github.com/ChristopherVR/ooxml/commit/d61c9105d7b2ffd14426ae1e4f1a18d5da7d51f8))
- **xlsx:** Add the database functions (DSUM, DCOUNT, DGET and the rest) (by @ChristopherVR) ([8062b9d](https://github.com/ChristopherVR/ooxml/commit/8062b9d38729d74ae9e10ea279963e5d21fa03f4))

## [0.15.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.15.0) - 2026-10-04

### Features

- **teams:** Add the team-workspace logic area (by @ChristopherVR) ([c3cca75](https://github.com/ChristopherVR/ooxml/commit/c3cca752c7833b1e1f318c0c67287c5d0bff3a9e))

### Bug Fixes

- **teams:** Open files through short-lived signed links, not the token (by @ChristopherVR) ([5dcbc38](https://github.com/ChristopherVR/ooxml/commit/5dcbc38076192690018d1b37cc17fc042dfc4b6c))

### Dependencies

- **deps:** Update all dependencies (by @ChristopherVR) ([d13b03a](https://github.com/ChristopherVR/ooxml/commit/d13b03ad9cb10c74655d699e7799d11aca4b30a0))

## [0.14.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.14.1) - 2026-10-03

### Bug Fixes

- **collab:** Accept broadcast bytes cloned from another realm (by @ChristopherVR) ([03eb043](https://github.com/ChristopherVR/ooxml/commit/03eb0431c304641ba4e3f4e235625bc54c545105))

## [0.14.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.14.0) - 2026-10-03

### Features

- **collab:** Add broadcast channel transport and package adapter (by @ChristopherVR) ([9aa3f4a](https://github.com/ChristopherVR/ooxml/commit/9aa3f4ab8bbca06ede53c779e72342f3c8cb51ef))

## [0.13.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.13.0) - 2026-10-03

### Features

- **visio:** Import legacy VSD using the shared binary model (by @ChristopherVR) ([9810823](https://github.com/ChristopherVR/ooxml/commit/9810823ded5e2b1d6268914b7c9bd55a5ba62d0a))

## [0.12.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.12.0) - 2026-10-03

### Features

- **visio:** Admit proven inherited master shape moves (by @ChristopherVR) ([6cb176f](https://github.com/ChristopherVR/ooxml/commit/6cb176f4b8c58cb21b7aed30259e1dfc94371fb9))

### Performance

- **xlsx:** Reuse spill cells and index short row footprints (by @ChristopherVR) ([c3b7d37](https://github.com/ChristopherVR/ooxml/commit/c3b7d37c3cf2596a381b3b3d6ebce7a56a1e9aec))
- **xlsx:** Reuse validated full recalculation ordering (by @ChristopherVR) ([490f124](https://github.com/ChristopherVR/ooxml/commit/490f124e215853515c34d3f2504a700a62a97ee1))

## [0.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.11.0) - 2026-10-03

### Features

- **visio:** Move independently proven master instances (by @ChristopherVR) ([d6fc328](https://github.com/ChristopherVR/ooxml/commit/d6fc32885af6a7afe704a22337057a12c215dd3e))
- **automation:** Centralize document tools and compose MCP servers (by @ChristopherVR) ([8c586b5](https://github.com/ChristopherVR/ooxml/commit/8c586b56df6b5853cfb9dd971073a04687d985b0))

### Chores

- **style:** Format existing docs and package configuration (by @ChristopherVR) ([09a7466](https://github.com/ChristopherVR/ooxml/commit/09a7466e8289e8f1cd0165e7830138f73b93fcf2))

## [0.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.10.0) - 2026-10-03

### Features

- **visio:** Prove independent edits around active masters (by @ChristopherVR) ([5590c8a](https://github.com/ChristopherVR/ooxml/commit/5590c8af893e81b8a3d9f3f8874c9434821b6abd))
- **visio:** Evaluate bounded numeric formulas (by @ChristopherVR) ([2343de2](https://github.com/ChristopherVR/ooxml/commit/2343de2d82d863b7d9f765c07b8484b97a96917a))
- **crypto:** Share OOXML encryption, signatures, links and properties (by @ChristopherVR) ([050df71](https://github.com/ChristopherVR/ooxml/commit/050df71849a7ceae5bef03334c03a5bd4aeadc38))

### Bug Fixes

- **xlsx:** Fix 50+ Excel mismatches found in a full core review (by @ChristopherVR) ([4b4c7a0](https://github.com/ChristopherVR/ooxml/commit/4b4c7a006b22fe915ab9e682c37b20621c4869db))

## [0.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.9.0) - 2026-10-03

### Features

- Share chart text and svg geometry algorithms (by @ChristopherVR) ([bc2a7cd](https://github.com/ChristopherVR/ooxml/commit/bc2a7cdf2e5c77a2c7b1d92c63ba2b5188a1cbee))

## [0.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.8.0) - 2026-10-03

### Features

- **docx:** Preserve edits to cell vertical alignment (by @ChristopherVR) ([939eddf](https://github.com/ChristopherVR/ooxml/commit/939eddf3eb08a9333c399a1e46ec9c2f39150cdd))
- **docx:** Map layout fragments to source text ranges (by @ChristopherVR) ([55cbd6b](https://github.com/ChristopherVR/ooxml/commit/55cbd6bff039de1d383ef9434d3d54051e90357c))

## [0.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.7.0) - 2026-10-03

### Features

- **visio:** Add atomic geometry editing and bounded recalculation (by @ChristopherVR) ([dc60e01](https://github.com/ChristopherVR/ooxml/commit/dc60e01ff97ae4db5e346c9942cd4e9052ba7b9d))

## [0.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.6.0) - 2026-10-03

### Features

- **digest:** Add a shared area for synchronous digests (by @ChristopherVR) ([5094d3d](https://github.com/ChristopherVR/ooxml/commit/5094d3dd74f4313c7312867aec20ef25a4a344a4))
- **docx:** Preserve edits to individual table cell margins (by @ChristopherVR) ([c413404](https://github.com/ChristopherVR/ooxml/commit/c41340440621e94628cd26728b5947d493b2e4e7))
- **docx:** Preserve imported equations as display-only runs (by @ChristopherVR) ([7114aed](https://github.com/ChristopherVR/ooxml/commit/7114aed5e79a051dba9060129c3938b420144497))

### Bug Fixes

- **xlsx:** Verify Excel's modern sheet password hash (by @ChristopherVR) ([b38a0b7](https://github.com/ChristopherVR/ooxml/commit/b38a0b79b65f5bd00484fe9060fe1d065bb6e5ee))
- **xlsx:** Keep removed passwords removed and check every hash (by @ChristopherVR) ([5ef0c50](https://github.com/ChristopherVR/ooxml/commit/5ef0c503f1c6b48bd3ac15bb805a587a7e485d6a))

### Testing

- **pptx:** Preserve smartart across repeated save and reload (by @ChristopherVR) ([0a94952](https://github.com/ChristopherVR/ooxml/commit/0a949525b65b879dd10bad2641658e68d4c48036))

## [0.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.5.0) - 2026-10-03

### Features

- **math:** Share equation converters across office formats (by @ChristopherVR) ([2763d2a](https://github.com/ChristopherVR/ooxml/commit/2763d2afe28f0e3d7dead91d25d2011d2f618dc1))

### Bug Fixes

- **docx:** Preserve edited shading and automatic table widths (by @ChristopherVR) ([1d15587](https://github.com/ChristopherVR/ooxml/commit/1d15587d642872bda18c468d6dba13a1b2c39c33))

## [0.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.4.0) - 2026-10-02

### Features

- **visio:** Round bounded open orthogonal connectors (by @codex) ([2c6e66a](https://github.com/ChristopherVR/ooxml/commit/2c6e66afa7520e882d89498bebd117eb966476ea))
- **opc:** Add SpreadsheetML namespaces and relationship types (by @ChristopherVR) ([adc12c1](https://github.com/ChristopherVR/ooxml/commit/adc12c17c0255f56443cd5aea45e307eb6e68ae1))
- **xlsx:** Add the SpreadsheetML area (by @ChristopherVR) ([981e75b](https://github.com/ChristopherVR/ooxml/commit/981e75bf9f84dbedb8aafa99fea236c580cba9c2))

### Testing

- **xlsx:** Restore the Office user name after generating fixtures (by @ChristopherVR) ([2d9d2f9](https://github.com/ChristopherVR/ooxml/commit/2d9d2f950e3b43bad6811212850f0ecf2f0eb92b))

## [0.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-core@0.3.0) - 2026-10-02

### Features

- **visio:** Add bounded read-only VSDX scene core (by @codex) ([dee6d0d](https://github.com/ChristopherVR/ooxml/commit/dee6d0dd475d951e6fdb59994cc217674d496cd0))
- **visio:** Add bounded saves, fills and worker vector import (by @codex) ([7364222](https://github.com/ChristopherVR/ooxml/commit/7364222cc9687da5e10a5992c2bf373cb6d68d98))

## [0.2.0](https://github.com/ChristopherVR/ooxml-core/releases/tag/@christophervr/ooxml-core@0.2.0) - 2026-10-01

### Features

- **diagram:** Add a format-neutral SmartArt area (by @ChristopherVR) ([d5fc851](https://github.com/ChristopherVR/ooxml-core/commit/d5fc85134c512afc6109316b719659937c8c90da))
- **docx:** Read SmartArt drawings and preserve them on save (by @ChristopherVR) ([ab0e611](https://github.com/ChristopherVR/ooxml-core/commit/ab0e6113475918090d16249d3cbb850403d61339))
- **docx:** Add layout and load areas moved from docx-viewer (by @ChristopherVR) ([7350cc1](https://github.com/ChristopherVR/ooxml-core/commit/7350cc1ae92f5b682ebe809d173c3bd6252ea847))
- **collab:** Add the format-neutral collaboration area (by @ChristopherVR) ([f4cb051](https://github.com/ChristopherVR/ooxml-core/commit/f4cb0519a3d61cce7b6e0b829fe7ee6c064a6fd2))

### Refactor

- **pptx:** Re-import SmartArt parsers from the diagram area (by @ChristopherVR) ([f7a6f3a](https://github.com/ChristopherVR/ooxml-core/commit/f7a6f3acf856f42294ca3a9d1e051a79e22e6a0b))

### Testing

- **pptx:** Commit the e2e deck snapshot and stop reading from pptx-viewer (by @ChristopherVR) ([c3e0979](https://github.com/ChristopherVR/ooxml-core/commit/c3e09792c624155c9de416e844ba01b257218234))

### Build & CI

- Run the build steps in parallel and stop prepack rebuilding (by @ChristopherVR) ([4d25238](https://github.com/ChristopherVR/ooxml-core/commit/4d25238854ddf6169fbe4f72e535e6b78b27dfec))
- Automate releases from conventional commits with OIDC publishing (by @ChristopherVR) ([09d5a8b](https://github.com/ChristopherVR/ooxml-core/commit/09d5a8b7a09d045d525b1ce5b19b28844fcd2f6b))

### Chores

- **ui:** Scaffold the @christophervr/office-ui workspace package (by @ChristopherVR) ([6bb6ddd](https://github.com/ChristopherVR/ooxml-core/commit/6bb6ddd0e1bd3594996810639232070239b225a4))

## [0.1.0](https://github.com/ChristopherVR/ooxml-core/releases/tag/@christophervr/ooxml-core@0.1.0) - 2026-10-01

### Features

- **opc:** Add @christophervr/ooxml-opc (relationships, content types, zip helpers) (by @ChristopherVR) ([08e5427](https://github.com/ChristopherVR/ooxml-core/commit/08e5427cd24ab1ae03ba05fd0faef76a65ddeda1))
- **docx:** Move the Word core (model, parser, serializer, editing) into the docx area (by @ChristopherVR) ([b4f83e1](https://github.com/ChristopherVR/ooxml-core/commit/b4f83e123d492414258261095e72c8113459a630))
- **pptx:** Move the PowerPoint core from pptx-viewer into src/pptx (by @ChristopherVR) ([4638a2a](https://github.com/ChristopherVR/ooxml-core/commit/4638a2a991881d1e0b7fb9d89988bfd284911648))
- **pptx:** Write gradient fills for chart series and data points (by @ChristopherVR) ([3d80333](https://github.com/ChristopherVR/ooxml-core/commit/3d80333e33ed54240c488102b665fc3ef45a8377))

### Refactor

- One published package, @christophervr/ooxml-core, with an area per subpath (by @ChristopherVR) ([c8d5ef1](https://github.com/ChristopherVR/ooxml-core/commit/c8d5ef1acd2f7d545f8b5178a7101204064a0850))
- Treat docx and pptx symmetrically; publish via OIDC (by @ChristopherVR) ([1272e23](https://github.com/ChristopherVR/ooxml-core/commit/1272e2331f542bd01050303492fa9423aef359ee))

### Testing

- **pptx:** Declare group-drill.pptx in the fixture manifest; sync missing e2e decks every run (by @ChristopherVR) ([7a1b245](https://github.com/ChristopherVR/ooxml-core/commit/7a1b245f9d9bb342bcf6ea296fe3887da13c139c))

### Build & CI

- Compile ooxml-units to dist and export it for consumers (by @ChristopherVR) ([f7476df](https://github.com/ChristopherVR/ooxml-core/commit/f7476df1dc88fdaac213a44a2616afaf4fad4314))
- **pptx:** Subpath exports, relaxed tsconfig project and dual-format bundle for the pptx area (by @ChristopherVR) ([359be0b](https://github.com/ChristopherVR/ooxml-core/commit/359be0b60bb5f9b82df5d1a89fcb20d90dd4ad76))

### Chores

- Add CI, release workflow, package smoke test and community files (by @ChristopherVR) ([f1d4805](https://github.com/ChristopherVR/ooxml-core/commit/f1d48053fb86244b129de8d2bf96cc77ecf7f0eb))
