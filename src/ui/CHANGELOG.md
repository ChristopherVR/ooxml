# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this package, newest first. Major releases are written by hand; the other
entries are generated from [Conventional Commits](https://www.conventionalcommits.org).

## [3.10.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.10.1) - 2027-01-02

### Bug Fixes

- **visio:** Draw form controls ([56bd22b](https://github.com/ChristopherVR/ooxml/commit/56bd22b1c06bdaabff5700f16556acc5a0e77099))
- **visio:** Keep the thin lines of embedded pictures visible ([278521c](https://github.com/ChristopherVR/ooxml/commit/278521c48a824a9d55fb821ce925f21dc8a69a59))
- **visio:** Keep pages with many sizes of a metafile in their limits ([64c5f52](https://github.com/ChristopherVR/ooxml/commit/64c5f52ffacd03dd8b2386c784ba2cac2a68913b))
- **visio:** Keep the width of fonts that the browser does not find ([36edfa1](https://github.com/ChristopherVR/ooxml/commit/36edfa1b3065398fae1196b8c5309c7eaca3b59d))
- **visio:** Keep the width of bold text in fonts without a bold ([6eea818](https://github.com/ChristopherVR/ooxml/commit/6eea8189e923b8dd36bb00e85bc36ce63295c9a3))
- **visio:** Draw a missing font in the other font its text names ([92a4a04](https://github.com/ChristopherVR/ooxml/commit/92a4a04d67a8ea3fed28f205e70c659ece87c0fc))
- **visio:** Draw with the free copies of Arial Narrow and Segoe UI ([aaa9ec2](https://github.com/ChristopherVR/ooxml/commit/aaa9ec296fd3458028fa99b85f7d58d6bf13c743))
- **visio:** Take letters an installed font lacks from Calibri ([61ae894](https://github.com/ChristopherVR/ooxml/commit/61ae894026deeb4803c0f64d573b7e738fbc0479))
- **visio:** Export pages full of text in fonts with long lists ([24eea63](https://github.com/ChristopherVR/ooxml/commit/24eea63ae6f62bec419eb7ccb880d639ce6f12a8))
- **visio:** Keep collaborators on a page that a font paints again ([ee500a6](https://github.com/ChristopherVR/ooxml/commit/ee500a6941505077b946a785c75ace84a2e865e5))
- **visio:** Keep thin lines and odd scales right in a rounded SVG ([fcd9aca](https://github.com/ChristopherVR/ooxml/commit/fcd9aca6510210af2445eac4f4e0c573b897def5))
- **pdf:** Find the paint around shapes in many nested groups ([55f53db](https://github.com/ChristopherVR/ooxml/commit/55f53db936fee5d4d3a970966e0404f4c501428f))
- **deps:** Update emf-converter to 5.3.0 ([2b02b48](https://github.com/ChristopherVR/ooxml/commit/2b02b48b1136f34147e3a377a993113a58a391df))
- **pptx:** Keep early edits that a busy machine applies late ([e9783cf](https://github.com/ChristopherVR/ooxml/commit/e9783cfbaa635a9508ec0e2c5a7f450df7e9c296))

### Performance

- **visio:** Leave out gradient stops between two of their own color ([ec229d6](https://github.com/ChristopherVR/ooxml/commit/ec229d696a8f59f8f5c0a799a62f492bf1181ff7))
- **visio:** Write what the shapes of an exported page share once ([db7f684](https://github.com/ChristopherVR/ooxml/commit/db7f684a0b40d69bffaba112d47cb107ba420f49))
- **visio:** Round the coordinates of an exported page ([de13d72](https://github.com/ChristopherVR/ooxml/commit/de13d72312b414906a9fe07e7cd1108482377001))

### Refactor

- **visio:** Pass the compact form of an SVG with its options ([e874584](https://github.com/ChristopherVR/ooxml/commit/e87458431e6ce58f2315e27dd1a436765ebc39b3))

### Testing

- **visio:** Load the solids module in the glow cap tests ([cc39e43](https://github.com/ChristopherVR/ooxml/commit/cc39e43d6c4aa974c13774124a95b0da4aea52b3))
- **visio:** Export pages as full as those exported before ([66003d7](https://github.com/ChristopherVR/ooxml/commit/66003d78934c6930224a2fc56619f8e11ec8fbd5))

### Styling

- **visio:** Format the presence test ([ff65322](https://github.com/ChristopherVR/ooxml/commit/ff65322fefcd109a441e8cecfff051d4cc6eaa38))

## [3.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.10.0) - 2027-01-01

### Features

- **xlsx:** Share embedded documents across workbook editors ([b704526](https://github.com/ChristopherVR/ooxml/commit/b70452665b8fc7fd753f71093a7836fdb32b143b))

### Bug Fixes

- **xlsx:** Copy embedded office files within a workbook ([ae9217b](https://github.com/ChristopherVR/ooxml/commit/ae9217b845616b69d9728b43fdac7d92eb3be562))
- **xlsx:** Enforce sheet limits before sharing embedded files ([4a58047](https://github.com/ChristopherVR/ooxml/commit/4a5804769b4470b45f219ea631db821de243c603))
- **docx:** Restore rows when peers empty a shared table ([6d25726](https://github.com/ChristopherVR/ooxml/commit/6d25726ff45314d5f9fafacb6515149d86362952))
- **pptx:** Recover early edits when a long deck reloads ([d673861](https://github.com/ChristopherVR/ooxml/commit/d673861153efd970e3bb6cb74be2ca359ae0decb))
- **pptx:** Recover copied slides and later edits during opening ([f63c68c](https://github.com/ChristopherVR/ooxml/commit/f63c68c9edd815f6a468b8226ac6be6e5ed8c787))
- **xlsx:** Preserve edits while shared attachments are pending ([0556d93](https://github.com/ChristopherVR/ooxml/commit/0556d938a24665a668ace64a9ff3ee5b932323cc))
- **pptx:** Remember retained decks after changing sessions ([463f7da](https://github.com/ChristopherVR/ooxml/commit/463f7da698fb6202ae8b6c5aa8f2c68539bafc55))
- **docx:** Align shared table edits after overlapping undo ([1b3bcd1](https://github.com/ChristopherVR/ooxml/commit/1b3bcd1321894963666720b4749cba7b40d43157))
- **docx:** Keep footnotes supplied to the paste command ([9aaed8a](https://github.com/ChristopherVR/ooxml/commit/9aaed8a8e9b89ad6d2bb7b28ec0f4f10b67b656e))
- **docx:** Inspect hidden floating VML pictures ([ec96304](https://github.com/ChristopherVR/ooxml/commit/ec96304be7240925cb4eb5232cb709598758755a))
- **xlsx:** Match displayed filter values and calendar dates ([41fac08](https://github.com/ChristopherVR/ooxml/commit/41fac0808eba24ea876e4540e08179bd66817090))
- **docx:** Respect the cross-window paste setting for cached pictures ([b70444a](https://github.com/ChristopherVR/ooxml/commit/b70444af51e72e4669b7423aaaadad3b6848677a))

### Performance

- **docx:** Keep shared table widths with their columns ([9a37b7e](https://github.com/ChristopherVR/ooxml/commit/9a37b7e1e450223995c80a45ae67a74f3842bd7d))

### Testing

- **ui:** Use a real table cell and preserve recovery defaults ([3aa6263](https://github.com/ChristopherVR/ooxml/commit/3aa626334890851e92c20ba9358ec359fda25a07))

## [3.9.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.9.1) - 2027-01-01

### Bug Fixes

- **visio:** Keep enlarged EMF hairlines one pixel wide ([d2a1d5c](https://github.com/ChristopherVR/ooxml/commit/d2a1d5c59aae8cdeeac2e158edc5addb1e2f9659))
- **docx:** Align shared table rows after a co-author leaves ([c106705](https://github.com/ChristopherVR/ooxml/commit/c1067055d31e67b02d8c355551ab350d2fa25ba5))
- **visio:** Report data links lost during a shared refresh ([d769fc2](https://github.com/ChristopherVR/ooxml/commit/d769fc2338aab41a1585a911eec27df71cfbab54))
- **docx:** Keep shared table repairs stable through later edits ([f18136e](https://github.com/ChristopherVR/ooxml/commit/f18136e823b42c4677a39c2d7f86d20ca3ff474e))

### Other

- Integrate collaboration fixes and Visio pen widths ([abcc042](https://github.com/ChristopherVR/ooxml/commit/abcc0427e738644c8b68170bd9af9005410548bc))

### Testing

- **visio:** Wait for the shared drawing before checking a refresh ([4adb773](https://github.com/ChristopherVR/ooxml/commit/4adb773fcc9e6b19fc9991ed09f50fffd9788978))

## [3.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.9.0) - 2026-12-31

### Features

- **pptx:** Let a host drive drawing, the AI bridge and the top row ([1e6f435](https://github.com/ChristopherVR/ooxml/commit/1e6f4358184a3fdbc79c11fafa0e8f18925623a8))
- **ai:** Preview native drafts and verify edits in the workspace ([1af024b](https://github.com/ChristopherVR/ooxml/commit/1af024bea182e68f6be07d68e7603c2635176447))
- **ui:** Build the Accessibility options and tidy Customize Ribbon ([637e6a1](https://github.com/ChristopherVR/ooxml/commit/637e6a1c09870be86072180fa45c63ececbf3bd9))
- **pptx:** Show the accessibility status in the status bar ([816f34b](https://github.com/ChristopherVR/ooxml/commit/816f34bb250cd99643e0aa90dfd583449bbb1739))

### Bug Fixes

- **ui:** Show TIFF pictures in Word and Excel ([6ef30cc](https://github.com/ChristopherVR/ooxml/commit/6ef30cc292ec9a11d9bebe52fa99472064ff06fd))
- **docx:** Let a host size the style gallery's buttons ([c90ff49](https://github.com/ChristopherVR/ooxml/commit/c90ff49f761c28e05618421f3d384638e3f051f0))
- **xlsx:** Keep the Advanced options page inside its window ([22a9ecd](https://github.com/ChristopherVR/ooxml/commit/22a9ecdc2bca2fb6f7d4cba23db64b3feaf2e7dc))
- **ui:** Keep an account's name out of the stored user name ([5107801](https://github.com/ChristopherVR/ooxml/commit/5107801a5e59e8eedaa6cac4c68236f73726b315))
- **ui:** Bring the element manifest up to date ([963996e](https://github.com/ChristopherVR/ooxml/commit/963996e51653fbc7a0554c2b7f4dd1d2cff62112))
- **xlsx:** Show the focus cell band in page layout view ([a700bf3](https://github.com/ChristopherVR/ooxml/commit/a700bf3eab0d44f4d50bcdbe9d4d37343fb1f911))
- **pptx:** Describe the status bar result of the accessibility pane ([d7badc6](https://github.com/ChristopherVR/ooxml/commit/d7badc6422287c5ea65f87e2d477709760a01a22))
- **ui:** Count changes by others that arrive with an automatic save ([9404212](https://github.com/ChristopherVR/ooxml/commit/9404212c21edc44fd8ecb0be07a9f79885be5087))

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

### Testing

- **pptx:** Find a designed slide's title and body by their text ([220f4e7](https://github.com/ChristopherVR/ooxml/commit/220f4e72b97db1f4f550fab49f07794ecacd8cc0))

## [3.8.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.8.3) - 2026-12-30

### Bug Fixes

- **ui:** Prevent edits to the temporary page while Word loads ([c7b413e](https://github.com/ChristopherVR/ooxml/commit/c7b413ef20d6e620813a9c122b6d971a6b4ec9f6))
- **ui:** Track loading slide fonts when WebKit omits the face list ([be271e4](https://github.com/ChristopherVR/ooxml/commit/be271e4ecf3908d8a3e9b88edfe022c084d71f0b))
- **pptx:** Keep typing in place after accepting a comment mention ([d295ea2](https://github.com/ChristopherVR/ooxml/commit/d295ea241316293acf3efc72fcea74ed2861c8c3))
- **docx:** Keep focus while an edited copy is read ([cdc9645](https://github.com/ChristopherVR/ooxml/commit/cdc964500677e56c0bf513810e90f427c47b1336))

## [3.8.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.8.2) - 2026-12-30

### Bug Fixes

- **docx:** Ask before undo removes shared table text ([2cda2b7](https://github.com/ChristopherVR/ooxml/commit/2cda2b731fdf09a8c8ff6bb4fb708cd29d288673))
- **pptx:** Undo saved chart pastes on empty or reread layouts ([112cbc4](https://github.com/ChristopherVR/ooxml/commit/112cbc47e678f66d42889d399bc8bc74191b6b40))
- **xlsx:** Keep graphics fill on grouped icons without a style ([982592a](https://github.com/ChristopherVR/ooxml/commit/982592a9a46122f1cb1dbc83eb142fe21369260d))

## [3.8.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.8.1) - 2026-12-30

### Bug Fixes

- **visio:** Preserve 3d turns, flat labels and face drawing order ([e96261e](https://github.com/ChristopherVR/ooxml/commit/e96261e0de5efc043426417c858718f3ee5fe718))
- **visio:** Light pictures and carry their colours over bevels ([aaabf12](https://github.com/ChristopherVR/ooxml/commit/aaabf1230bf4e5cd1ced010480dd66ff3fca871e))
- **visio:** Centre turned groups on the drawing inside them ([32dad7a](https://github.com/ChristopherVR/ooxml/commit/32dad7a98d5f335cc6696527ca425e3f86e86abb))
- **visio:** Place flipped labels when measuring turned groups ([52dd718](https://github.com/ChristopherVR/ooxml/commit/52dd7182150c87ec0edc598beef1e9f5c863dc73))
- **visio:** Project shadows and preserve pictures at depth ([5f3b9fe](https://github.com/ChristopherVR/ooxml/commit/5f3b9fe0b6e3c8949d30754857b7e58f2d061703))
- **visio:** Turn 3-D shapes past half a turn as Visio does ([84a58c1](https://github.com/ChristopherVR/ooxml/commit/84a58c13b386ef0f36d9fe894184ee4bb51fde58))
- **visio:** Regression: hide what lies inside another 3-D solid ([895af5b](https://github.com/ChristopherVR/ooxml/commit/895af5b52fe5324ab3aa3d2e1f3ea9222fb875f9))
- **visio:** Clip 3-D members against visible faces in one pass ([4595585](https://github.com/ChristopherVR/ooxml/commit/459558505c954dd7c02df21e2de1eb87a7825227))
- **visio:** Fit indents and tabs to labels with signed margins ([7c4b4f4](https://github.com/ChristopherVR/ooxml/commit/7c4b4f4d9a5fb6690ecea28ca698e15b39f5629c))
- **visio:** Match equivalent turns in the rotation gallery ([dde1585](https://github.com/ChristopherVR/ooxml/commit/dde158543386535d897082be33c3f24328617e78))
- **visio:** Tint inset solids through translucent panels ([c783172](https://github.com/ChristopherVR/ooxml/commit/c783172582f1d4e881559244de18e640552ed885))

### Other

- Integrate Visio pull requests #1196 through #1200 ([5e21d0c](https://github.com/ChristopherVR/ooxml/commit/5e21d0c9114e0e3ed1c829ab381c7ee0427b2147))

### Performance

- **visio:** Load the 3d painter with the first turned drawing ([b2d4bdc](https://github.com/ChristopherVR/ooxml/commit/b2d4bdc2e7deaf48f7da8acdc1b74cd9f79d30c8))

## [3.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.8.0) - 2026-12-29

### Features

- **visio:** Paint 3-D shapes in the light of Visio 16 ([f6a55d0](https://github.com/ChristopherVR/ooxml/commit/f6a55d0c347cd5c12bb64266f8c23697fbe3189c))
- **visio:** Paint pictures and round gradients in custom patterns ([7c2f283](https://github.com/ChristopherVR/ooxml/commit/7c2f2839dae9f86098a525f59bddc5ec10371f17))
- **visio:** Round the corners of every outline ([6425c4d](https://github.com/ChristopherVR/ooxml/commit/6425c4d1251afc64a375fc01a34e155ac8dc0baa))
- **visio:** Show the formats of a text while it is edited ([20f1869](https://github.com/ChristopherVR/ooxml/commit/20f1869ed200ba8f19dcbe0fb4493f5f750c6905))
- **visio:** Add rows, tracing and style sheets to the shapesheet window ([66f1778](https://github.com/ChristopherVR/ooxml/commit/66f1778a2040a307b44fb7d64bc818585c2b98ce))
- **visio:** Offer three styles of each data graphic callout ([9dcf851](https://github.com/ChristopherVR/ooxml/commit/9dcf851c4ff958707337b647f1ccf7504b51dd9c))
- **visio:** Add operations and behavior to the developer tab ([e9ee561](https://github.com/ChristopherVR/ooxml/commit/e9ee561ee56c0a2d67e057485a82d9d1d65aedf2))
- **pptx:** Take a picture as the table background ([92c7620](https://github.com/ChristopherVR/ooxml/commit/92c76203edadf4ba3cfb7b47723446a898ed56a8))
- **pptx:** Add Table Design Shading textures with tiled cell fills ([f3fa717](https://github.com/ChristopherVR/ooxml/commit/f3fa717c8548dc1738b547a611153424e58338ae))
- **pptx:** Keep the links of words converted to SmartArt ([7d073ad](https://github.com/ChristopherVR/ooxml/commit/7d073ad2c7cbc4ceef9db48d389ba3153b71b28c))
- **pptx:** Resize and reshape SmartArt that has no drawing yet ([fdb0c57](https://github.com/ChristopherVR/ooxml/commit/fdb0c57c02c6a2daaa58cb83646701eb29e0b991))
- **pptx:** Take EMF, WMF and TIFF pictures in Picture Format ([01342ee](https://github.com/ChristopherVR/ooxml/commit/01342ee651578576ca781e4660f62e7ae9d7f557))
- **pptx:** Undo master and layout commands in every binding ([8c99607](https://github.com/ChristopherVR/ooxml/commit/8c9960795eeec9aa39bbf39acb15a099da20b65c))
- **pptx:** Mark slides others changed and add Show Changes ([7c24f25](https://github.com/ChristopherVR/ooxml/commit/7c24f256b44c65dabaa3365e34579dd4f9922731))

### Bug Fixes

- **visio:** Turn the shadow of a text in 3-D with it ([fd24c29](https://github.com/ChristopherVR/ooxml/commit/fd24c2988f0579c3c28f9640a95673dde2246a13))
- **visio:** Cast the shadow of flat text as Visio 16 does ([4a0be9d](https://github.com/ChristopherVR/ooxml/commit/4a0be9d10e245bce3a9653db15697005a92fd5dc))
- **visio:** Shape glows of dashes and 3-D shapes as Visio does ([f4819de](https://github.com/ChristopherVR/ooxml/commit/f4819de8a476378152e7053a5008c4e762c93a53))
- **visio:** Give each of many turned bevels its share ([3099781](https://github.com/ChristopherVR/ooxml/commit/3099781d4b13b40041765b61bbf4fefd1ee61387))
- **visio:** Light the walls of 3-D shapes in their material ([507c1ed](https://github.com/ChristopherVR/ooxml/commit/507c1edcb11450e9b3359d13bec97516a9891606))
- **visio:** Put the glow of a turned solid around its back ([75f0157](https://github.com/ChristopherVR/ooxml/commit/75f0157832d3afa5a970ff62ef28df3f60b3c684))
- **visio:** Leave the edges of a turned solid sharp ([a181ff7](https://github.com/ChristopherVR/ooxml/commit/a181ff74e5311795662ea6479e008bb1d9441d10))
- **pdf:** Soften the edges of a shape with a bevel ([96601c0](https://github.com/ChristopherVR/ooxml/commit/96601c00a1b1113abe5167139925a604647add3f))
- **visio:** Draw the bevel of a master in the Shapes window ([48ecc21](https://github.com/ChristopherVR/ooxml/commit/48ecc21dbe1eb7c1644d909af31817649a461af9))
- **visio:** Delete words and lines in the formatted editor ([c672584](https://github.com/ChristopherVR/ooxml/commit/c672584b850784d4fd92db6ea36974b1d3a04b65))
- **pptx:** Show a dragged pane colour on the selected words ([499785d](https://github.com/ChristopherVR/ooxml/commit/499785ddfaede6a89f8a2dcb73ee8c11edff7be2))
- **pptx:** Select what desktop PowerPoint selects after undo and redo ([8e3f3fd](https://github.com/ChristopherVR/ooxml/commit/8e3f3fdbdef569dc01e327aee7998502e3566f44))
- **pptx:** Keep list editing working after a paragraph is dragged ([207d9f3](https://github.com/ChristopherVR/ooxml/commit/207d9f32f91cc074d2e541f351cbf302c25271dc))
- **pptx:** Mark edited comments unread and sync read state across tabs ([a7a4e18](https://github.com/ChristopherVR/ooxml/commit/a7a4e18360ba150268938485749d97d9370c8c64))
- **pptx:** Make the Wide cell margin preset 0.15 inch as PowerPoint does ([20027a1](https://github.com/ChristopherVR/ooxml/commit/20027a1ff4c10ea9d00023df8efd93b062e32aa5))
- **pptx:** Write PowerPoint's own table cell gradient variations ([11ae347](https://github.com/ChristopherVR/ooxml/commit/11ae347df66ba1235d5bb4f893e254fa6ad3d935))
- **pptx:** Draw converted SmartArt like PowerPoint and inside its box ([546d710](https://github.com/ChristopherVR/ooxml/commit/546d710b63a51b7ffe05020c10cc3a2088df0c8a))
- **pptx:** Save a shared session while a picture has not arrived ([0ae4310](https://github.com/ChristopherVR/ooxml/commit/0ae43105be0ef5af6361eb521d4b76608a94f496))
- **pptx:** Keep a quick click out of what redo selects ([257cd43](https://github.com/ChristopherVR/ooxml/commit/257cd436909639baeb760dec76933f9e7137ee3e))
- **pptx:** Keep a diagram laid out again inside its frame ([9b6f45e](https://github.com/ChristopherVR/ooxml/commit/9b6f45ec3269988f23556e2daff20f43cd560590))
- **ui:** Use picture resolution on insert, change and reset ([ad3b898](https://github.com/ChristopherVR/ooxml/commit/ad3b898b2f70849619c48a48fc240a5813c48a66))
- **ui:** Show the table background through see-through cells ([1b16790](https://github.com/ChristopherVR/ooxml/commit/1b16790e2196cd69fbff0ac302aeb6a647be831b))
- **pptx:** Show Show Changes only in a shared session ([ea00ead](https://github.com/ChristopherVR/ooxml/commit/ea00ead8fa71b398982451de1a8be07982c27a00))
- **pptx:** Note who changed a slide while they may still write ([69cea09](https://github.com/ChristopherVR/ooxml/commit/69cea094cee17fbcf37f9c1af6bfe38ed1276e95))
- **pptx:** Write the slide author note with the change itself ([b84ad7b](https://github.com/ChristopherVR/ooxml/commit/b84ad7b3c24cf35507e1f1e57dc2121de646d918))

### Performance

- **visio:** Load Refresh All later and keep the old size limit ([5857bd8](https://github.com/ChristopherVR/ooxml/commit/5857bd8bc9508768815caa945dab0d91ddcec251))
- **visio:** Load dialogs and rare edits when they are used ([43f2ec1](https://github.com/ChristopherVR/ooxml/commit/43f2ec1b8f776dd22fe557a774cb6b12e8759dca))
- **visio:** Load comment edits and three dialogs when they are used ([08888ca](https://github.com/ChristopherVR/ooxml/commit/08888cae671828fa7a615876bb470e629e07b0de))
- **drawingml:** Keep the fill textures out of the shared entry ([a370df6](https://github.com/ChristopherVR/ooxml/commit/a370df655e256ba39e990d856f55e7b0ebc69d42))

### Documentation

- **visio:** Correct what is open for rounded corners ([40513ab](https://github.com/ChristopherVR/ooxml/commit/40513ab366a5bdbef5afbf1bfe04cc5571f16aa5))

### Testing

- **visio:** Check the turned shadow of a text in the PDF as well ([f501abe](https://github.com/ChristopherVR/ooxml/commit/f501abea2f7649978ce80d842eae47e40dc24b93))
- **visio:** Name the skipped line glows by one anchored pattern ([d2779b0](https://github.com/ChristopherVR/ooxml/commit/d2779b04b152c759f12ed62d92ff6d585e79de2f))
- **pptx:** Load the designer before its tests wait for it ([caee955](https://github.com/ChristopherVR/ooxml/commit/caee955c12ec70cb5f1e4b570f8de865d001e8f9))

### Styling

- **pptx:** Format the parity fix files ([582ccff](https://github.com/ChristopherVR/ooxml/commit/582ccff72bff7f5d35394cf8e8cd590e352ee91a))

## [3.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.7.0) - 2026-12-28

### Features

- **visio:** Edit drawings of up to about 12,000 shapes ([f8f64b1](https://github.com/ChristopherVR/ooxml/commit/f8f64b1300dce2dca5b913cf96f523e2dff73e58))
- **visio:** Draw every kind of shadow as Visio does ([d060765](https://github.com/ChristopherVR/ooxml/commit/d0607657db9a0247acba504a8c694109da63c466))
- **visio:** Draw line gradients of every direction as Visio does ([39693e9](https://github.com/ChristopherVR/ooxml/commit/39693e98425000a779a46a706e481617d8161355))
- **visio:** Draw compound lines, dashes and ends as Visio does ([d29674a](https://github.com/ChristopherVR/ooxml/commit/d29674ad8f19d04498dd51f5e7a00bc7e09c269b))
- **visio:** Draw text lines and mixed directions as Visio 16 ([af8464f](https://github.com/ChristopherVR/ooxml/commit/af8464f20c4b77020b7c4b76bfa2e4af11aba01c))
- **visio:** Draw vertical text as Visio 16 ([7f3aedf](https://github.com/ChristopherVR/ooxml/commit/7f3aedf28f15f2a4447a3eec446d378d2b952386))
- **visio:** Change the color of a layer in layer properties ([90a009d](https://github.com/ChristopherVR/ooxml/commit/90a009df01f1bcbd2ff2c19b2211b0b77776f5cb))
- **visio:** Add a format picture dialog and crop metafiles ([96ff510](https://github.com/ChristopherVR/ooxml/commit/96ff5109c3f13c2f489b5755b89185dd7660b9ed))
- **visio:** Write moves, sizes and flips into formulas as Visio does ([b602486](https://github.com/ChristopherVR/ooxml/commit/b6024864b68ba87be0cb0745c6b0ce3abebdc92c))

### Bug Fixes

- **visio:** Say why a metafile cannot be adjusted or cropped ([a0350f5](https://github.com/ChristopherVR/ooxml/commit/a0350f51cf8a768d565c2c321def34543416065d))
- **visio:** Open the large drawings Visio saves ([8fa9626](https://github.com/ChristopherVR/ooxml/commit/8fa96260222921b5253f5cf286f1d247a2ffbc68))
- **visio:** Keep a text too long to write when its row is edited ([574f1c8](https://github.com/ChristopherVR/ooxml/commit/574f1c86af3a045f72c4a49654c59fbeabd82ba5))
- **visio:** Give the parsing worker the heap limit of its page ([4d54725](https://github.com/ChristopherVR/ooxml/commit/4d547254ad66479e7746061403934acc52dff4b7))
- **visio:** Say beside a page that shapes are missing from it ([42cc627](https://github.com/ChristopherVR/ooxml/commit/42cc627c6c47b8fa84943da0429bc045363b6a6e))
- **visio:** Keep the masters of a drawing between reads of its pages ([02342c9](https://github.com/ChristopherVR/ooxml/commit/02342c9d2470a8f8ec9682a9b4847c3e68de4854))
- **visio:** Read the whole drawing when a changed page passes a limit ([88fecd3](https://github.com/ChristopherVR/ooxml/commit/88fecd3280c476a8d08a943258abb153a86e1075))
- **ui:** Keep a removed editor collectable when functions are inlined ([b62b0ab](https://github.com/ChristopherVR/ooxml/commit/b62b0abf1f81e07741b347bdb369440aef73e1e2))
- **visio:** Give edits on slow computers more time and keep typed text ([d4828cc](https://github.com/ChristopherVR/ooxml/commit/d4828ccf6e4ab05cc2f14b470bb9c4fbf45d5ae6))
- **visio:** Keep the memory of editing a large page to about 3 GB ([794b839](https://github.com/ChristopherVR/ooxml/commit/794b83983acf70e181c18feef2ee1f975a82df83))
- **visio:** Refuse a change past the edit limit, keep typed text aside ([d79e799](https://github.com/ChristopherVR/ooxml/commit/d79e79968d364195952809cc44d3d4338a438f63))
- **deps:** Update emf-converter to 5.1.3 ([99fca1c](https://github.com/ChristopherVR/ooxml/commit/99fca1c695cd2a9bbf740a118553e3002270a1aa))
- **visio:** Paint the classic gradients as Visio's page has them ([fda3c52](https://github.com/ChristopherVR/ooxml/commit/fda3c52b91b41524eb6b195502828fe6fbd53583))
- **visio:** Span line gradients over the area Visio gives them ([fd2ba1d](https://github.com/ChristopherVR/ooxml/commit/fd2ba1df3b52fe7241c6ab53ff24a3c29785ce58))
- **visio:** Mirror line gradients past the outline beside a fill ([6a57a5a](https://github.com/ChristopherVR/ooxml/commit/6a57a5a4c2828772c329415fabaddcf2ff09de99))
- **visio:** Paint arrowheads with the gradient of their line ([3f9d19e](https://github.com/ChristopherVR/ooxml/commit/3f9d19ee65a4a096d9af5d4d8791a84ea0f134d5))
- **visio:** Count compound lines by what they take in an export ([c9589e4](https://github.com/ChristopherVR/ooxml/commit/c9589e4d386675d7ad34645889a18b806220a1d3))
- **visio:** Fade the shadow of text with a background as one in PDF ([5f13d13](https://github.com/ChristopherVR/ooxml/commit/5f13d13d60e444093ea0986321f7f04ac1a217da))
- **visio:** Draw old and missing font names in Calibri as Visio 16 ([334148b](https://github.com/ChristopherVR/ooxml/commit/334148bfe7036af218273bf60658ed02cb507f12))
- **visio:** Bound the elements that the text of a page takes ([d2b838c](https://github.com/ChristopherVR/ooxml/commit/d2b838cb6763e1af73fd3b4dc21c35d3d5009bc1))
- **visio:** Draw one straight overline beside mixed vertical letters ([3d6e41e](https://github.com/ChristopherVR/ooxml/commit/3d6e41e46aa9c5af80f5a1377a3ebde50e347373))

### Performance

- **visio:** Keep converted pictures between edits ([0b2bc9b](https://github.com/ChristopherVR/ooxml/commit/0b2bc9b59f1d6442892ddb6da9417846d11608dd))
- **visio:** Draw large pages in WebKit without a :has() search ([6276ea7](https://github.com/ChristopherVR/ooxml/commit/6276ea7e5cdaf306263549d9616af33b7e971f77))
- **visio:** Keep ribbon updates off the shapes of a large page ([9290e77](https://github.com/ChristopherVR/ooxml/commit/9290e77fbf569210ddc017c129ddf16b7b0c7ded))
- **visio:** Load layer, data graphic and org chart import code later ([b6b349d](https://github.com/ChristopherVR/ooxml/commit/b6b349d7cc69522f79544a48309e0f357eb9f6a0))

### Documentation

- **visio:** Say once what reading a shared change returns ([a3ef968](https://github.com/ChristopherVR/ooxml/commit/a3ef968c308ee78716f448276387291503561e95))

### Testing

- **docx:** Follow prosemirror-view 1.45 in two editor tests ([84d7824](https://github.com/ChristopherVR/ooxml/commit/84d7824188443709cdf2c2d01864c27d6243245e))
- **visio:** Check Arabic digits in a row and marks in vertical text ([88dbd87](https://github.com/ChristopherVR/ooxml/commit/88dbd87ab217d4f4a90b85985927404a3f006454))
- **visio:** Follow the wider grouping and deletion in the ui ([fc141a4](https://github.com/ChristopherVR/ooxml/commit/fc141a44f32c15b02f2f1f3de7465e5dcc9750fc))
- **visio:** Check the room and the order of text drawn in parts ([1fd91d1](https://github.com/ChristopherVR/ooxml/commit/1fd91d186fc00e158d38712ea45f432641af973f))

### Dependencies

- **deps:** Bump emf-converter to 5.1.1 ([5f7daea](https://github.com/ChristopherVR/ooxml/commit/5f7daeaf3b14d01bb40508d64a526c3daf5fe8bc))
- **deps:** Bump emf-converter to 5.1.2 ([a3c66d6](https://github.com/ChristopherVR/ooxml/commit/a3c66d6500243a2a2ebabeab91eec3c29c2109ce))
- **deps:** Bump the production-minor-and-patch group across 1 directory with 30 updates ([fdb09d8](https://github.com/ChristopherVR/ooxml/commit/fdb09d848ae0ec1172d8484e659025d318e662db))
- **deps:** Merge the production group of 30 updates ([9363c46](https://github.com/ChristopherVR/ooxml/commit/9363c465279b22f689772e85de10b35a46c87a9e))

## [3.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.6.0) - 2026-12-28

### Features

- **visio:** Wire Review Spelling and Translate to host proofing providers ([af2eecf](https://github.com/ChristopherVR/ooxml/commit/af2eecffc48f17b5c7fe8cba1593faac89563e5b))
- **docx:** Support dragging left and right margins on horizontal ruler ([cb57476](https://github.com/ChristopherVR/ooxml/commit/cb574760aa2411403b3dd5aabd55316f6c26dce0))
- **docx:** Add vertical ruler with draggable margins in Print Layout ([39f0976](https://github.com/ChristopherVR/ooxml/commit/39f09767c4840b7b4d02f6c954beecf3b6a2f593))
- **pptx:** Honour accumulate=always on repeated animation behaviours ([c836034](https://github.com/ChristopherVR/ooxml/commit/c8360348f1830827d4f875499b1b1a9c445c609f))
- **docx:** Display and drag paragraph tab stops on horizontal ruler ([0d912be](https://github.com/ChristopherVR/ooxml/commit/0d912be48add76e11e64a57efeedf20d1e788cbc))
- **docx:** Show column gutters and table cell bounds on horizontal ruler ([f940ab8](https://github.com/ChristopherVR/ooxml/commit/f940ab8bbd9304071dfa601a6e6135341b8d6783))
- **pptx:** Parse and honour override and xfrmType in animation playback ([15737bd](https://github.com/ChristopherVR/ooxml/commit/15737bd7f3ad0c4e7f05c9cf8ee3cad5955964c5))
- **ui:** Add VBA debugger object expansion and inline variable editing ([3526463](https://github.com/ChristopherVR/ooxml/commit/352646371007560c12ba9af951544ed95866449e))
- **pptx:** Add animation behaviour attribute controls to Animations pane ([d0b910d](https://github.com/ChristopherVR/ooxml/commit/d0b910d2011647a86c1240dc1aa9bbf4e033d3c0))
- **visio:** Edit shape Language in Developer Shape Name dialog ([acb4ac4](https://github.com/ChristopherVR/ooxml/commit/acb4ac45fe8aa7f8ecaae97141535ce07a8aaf0d))
- **visio:** Graduate Visio from Beta to Stable ([6ba0828](https://github.com/ChristopherVR/ooxml/commit/6ba082849b6ea31ac9019df88741de2ec2394f6c))
- **xlsx:** Support R1C1 cell references in Insert Hyperlink dialog ([22fd2fc](https://github.com/ChristopherVR/ooxml/commit/22fd2fcad4ab97530820334884ff3c0d9b4ce69c))
- **pptx:** Add inner and perspective shadows to Table Design Effects ([af3c4bd](https://github.com/ChristopherVR/ooxml/commit/af3c4bd0c233ef3c8242c809cb436c8fb9a1e127))
- **pptx:** Wire Show Media Controls in Slide Show ribbon options ([492352c](https://github.com/ChristopherVR/ooxml/commit/492352c2d311748c92230e27dce759888d2351da))
- **pptx:** Enable hover media control bar during Slide Show when showMediaControls is on ([c2c24c6](https://github.com/ChristopherVR/ooxml/commit/c2c24c6f6b7afb12a5f1bdfcc91f7d638a578220))
- **pptx:** Enable SmartArt Format shape and WordArt style galleries without drawingShapes ([cb6c7b0](https://github.com/ChristopherVR/ooxml/commit/cb6c7b04bc4388b126f01e163fbc2eeb5311f09c))
- **docx:** Crop and wrap pictures in headers, footers and notes ([e18c52c](https://github.com/ChristopherVR/ooxml/commit/e18c52cb49883c6e8d6e246d3b239c1ddf36471a))
- **docx:** Put extra line spacing below the line in the editing view ([1ee4485](https://github.com/ChristopherVR/ooxml/commit/1ee4485f558066493e1c14658f28110d4101d873))
- **visio:** Keep the formats of stencil text while it is retyped ([8cf577f](https://github.com/ChristopherVR/ooxml/commit/8cf577f1f31b064cbfca9704f00208e93c5eca54))
- **visio:** Keep region gradients and picture-page text in PDFs ([5c1d1ec](https://github.com/ChristopherVR/ooxml/commit/5c1d1ec99e403e1029e0ecd6ad1a9ab9ee9a4579))
- **pptx:** Turn chart titles and tick labels as authored ([4c977d3](https://github.com/ChristopherVR/ooxml/commit/4c977d3a72191fef995e22222621f563d65ab5b1))
- **diagram:** Keep SmartArt connector lines in PowerPoint and caches ([fddfb35](https://github.com/ChristopherVR/ooxml/commit/fddfb35e2b5ec2dd1cbc0fb25cdcd44e57cb6b00))
- **ui:** Offer theme colors in graphics fill and keep them ([a55918e](https://github.com/ChristopherVR/ooxml/commit/a55918e41a79fc0ca769a1e3d81a5240aa7c25cb))
- **pptx:** List and change case for every selected element ([767ef6b](https://github.com/ChristopherVR/ooxml/commit/767ef6b47727fef56718d3814a203aca529ddc2a))
- **pptx:** Show mixed state on home tab and format pane controls ([6950f8c](https://github.com/ChristopherVR/ooxml/commit/6950f8cd94cf5645e531430d8c24b5a881b77015))
- **pptx:** Apply picture fills, bevels and sizes to a selection ([937848f](https://github.com/ChristopherVR/ooxml/commit/937848fa7202fcfe29426f721bfc046793777b30))
- **pptx:** Reuse slides with table styles, comments and fonts ([78153cf](https://github.com/ChristopherVR/ooxml/commit/78153cfb724b08de73c87469f0e2a697887bdb83))
- **pptx:** Paste table styles and let the newer copy win ([286c8e4](https://github.com/ChristopherVR/ooxml/commit/286c8e40b1e4f99ce42b5e2b8df9611d3d574432))
- **pptx:** Copy elements between browser windows ([f90b47c](https://github.com/ChristopherVR/ooxml/commit/f90b47c059ebeadc0fcad75399d32d081e8f3c0c))
- **visio:** Store inserted svg pictures as a png visio shows ([2b36bd1](https://github.com/ChristopherVR/ooxml/commit/2b36bd11fa8e5ab48ea87692d776145189c3925b))
- **visio:** Draw the wmf and richer emf previews of embedded objects ([8b0afcc](https://github.com/ChristopherVR/ooxml/commit/8b0afccb58925757bdc68153e95bdf90a1faa6cd))
- **xlsx:** Paint right-to-left sheets from the right ([1e01aec](https://github.com/ChristopherVR/ooxml/commit/1e01aecb09447a90b720ba4a2bf30c2240b2b339))
- **xlsx:** Edit right-to-left sheets as they are seen ([81cf042](https://github.com/ChristopherVR/ooxml/commit/81cf04265d0f8a1abf8fc93b19224dead70858e2))
- **xlsx:** Preview and print right-to-left sheets from the right ([41b84c4](https://github.com/ChristopherVR/ooxml/commit/41b84c485719ab90bb66f38a5823bdd07d8d7926))
- **xlsx:** Add page layout, sheet right-to-left ([d84f1ac](https://github.com/ChristopherVR/ooxml/commit/d84f1acc93618a16c53900cd4688803b0ab7bd34))
- **xlsx:** Read and align cell text by its reading order ([b6af675](https://github.com/ChristopherVR/ooxml/commit/b6af6758e035bcc8aaa9d4017889fb5ba6376453))
- **xlsx:** Keep the text direction of cells in ods and copied html ([198fd2c](https://github.com/ChristopherVR/ooxml/commit/198fd2c4a3c5a0f03377dca58c8632b7f5116173))
- **ui:** Let a host block macros in files from the internet ([ab5b926](https://github.com/ChristopherVR/ooxml/commit/ab5b926bd617a62ee83f2b72fcccfdc27103e4dd))
- **automation:** Run a macro of one workbook for another ([328e8d6](https://github.com/ChristopherVR/ooxml/commit/328e8d63662b78d4be62b69b0bbec40e0547315e))
- **xlsx:** Run macros that are in a linked workbook ([fd31300](https://github.com/ChristopherVR/ooxml/commit/fd31300bdfa9dfc377b9e2aa04b68e83ab5e3615))
- **pptx:** Add comment read-state contracts and strings ([2d845db](https://github.com/ChristopherVR/ooxml/commit/2d845db17f92b48be2ea649bbb8527dd005bc381))
- **ui:** Remember which comments were read on this device ([de37ad5](https://github.com/ChristopherVR/ooxml/commit/de37ad5ef2a19cab2958c7636da884fb42cc3d46))
- **pptx:** Track unread comments and their cues for the bindings ([6eac97a](https://github.com/ChristopherVR/ooxml/commit/6eac97ae1f12a9d2994091fa2b008227e0b25044))
- **pptx:** Add delete all ink for a slide or the whole deck ([a669310](https://github.com/ChristopherVR/ooxml/commit/a66931077f9bfa3aae82ef2115fc9d5759c32a51))
- **pptx:** Let hosts hide and command search find Delete All Ink ([4b6780e](https://github.com/ChristopherVR/ooxml/commit/4b6780eacb706581531f793dd4417b2fa69daa3b))
- **ui:** Share what each viewer needs for the comment read state ([7b5760d](https://github.com/ChristopherVR/ooxml/commit/7b5760dda815d143bd127a3c6f031478bc1d40df))
- **pptx:** Show unread comments and delete ink in the React viewer ([61dfd61](https://github.com/ChristopherVR/ooxml/commit/61dfd61897ecb583daa97c6a7612905ad1a95a9b))
- **pptx:** Show unread comments and delete ink in the Vue viewer ([7c6bb67](https://github.com/ChristopherVR/ooxml/commit/7c6bb67b5c410cd19da13d1b30ecf1b61af29d84))
- **pptx:** Show unread comments and delete ink in the vanilla viewer ([0d80d0b](https://github.com/ChristopherVR/ooxml/commit/0d80d0b9c80ecd3432038306ff659c5efdf8c5a2))
- **docx:** List nested bookmarks and go to table columns ([1c22618](https://github.com/ChristopherVR/ooxml/commit/1c22618d03874fb2be7bde3599a0846cadc69591))
- **pptx:** Let live versions arrive during a slide show ([09940a3](https://github.com/ChristopherVR/ooxml/commit/09940a30d6f6a3867ea124b1e17fad1c522c142a))
- **pptx:** Hand a changed deck to the audience during a show ([74a1aa5](https://github.com/ChristopherVR/ooxml/commit/74a1aa500129eb1ac19aa76261dc3b08a14e6c70))
- **pptx:** Add contracts and strings for Designer and the coach ([3204304](https://github.com/ChristopherVR/ooxml/commit/3204304586f9fd770b927628586d2b4ebf53d5b2))
- **pptx:** Keep slides updated during a slide show ([c24e772](https://github.com/ChristopherVR/ooxml/commit/c24e772ffab7a2f77efd0f88641cb379f3a98b11))
- **pptx:** Keep slides updated in the Vue slide show ([b1b11f6](https://github.com/ChristopherVR/ooxml/commit/b1b11f61f86dad97d8cdd97e34b6cbe71f05c7bd))
- **pptx:** Keep slides updated in the Angular slide show ([a69930c](https://github.com/ChristopherVR/ooxml/commit/a69930c83bc57400d8a5343d55dc10e4d19cf1df))
- **pptx:** Keep slides updated in the Svelte slide show ([f808fd7](https://github.com/ChristopherVR/ooxml/commit/f808fd7bbf485e0a43c5e33e75af79ca2d47d712))
- **pptx:** Let hosts turn live captions off everywhere ([f129b73](https://github.com/ChristopherVR/ooxml/commit/f129b73c1a301c2b0415e7b91ad15828fc112491))
- **xlsx:** Let recorded macros and new events run in the editor ([0232452](https://github.com/ChristopherVR/ooxml/commit/0232452ee0b87bec0498c43d47e40c70e24605bc))
- **docx:** Merge what two people write in one note or header ([e338f10](https://github.com/ChristopherVR/ooxml/commit/e338f106e035ff029934a53815d23fb68432bc47))
- **docx:** Add and delete columns while others edit the table ([f0833fb](https://github.com/ChristopherVR/ooxml/commit/f0833fb38f605624c3d64c1e658a4f531921e946))
- **docx:** Mention people in comments ([4ad2274](https://github.com/ChristopherVR/ooxml/commit/4ad2274a7fa18b7736f3a0045d372a25061da9a5))
- **docx:** Lay out and edit the spacing between table cells ([a7642f2](https://github.com/ChristopherVR/ooxml/commit/a7642f20a01329435cec28532615b7f7ffac6e93))
- **pptx:** Add the Designer pane and its host options ([441431a](https://github.com/ChristopherVR/ooxml/commit/441431a7797063ab3a845c847d6f64a50900b1af))
- **pptx:** Rehearse a slide show with a coach ([c2309be](https://github.com/ChristopherVR/ooxml/commit/c2309beed0297a6ccd2a5cfd53d1e5bdfb771607))
- **docx:** Mark a host's spelling and grammar findings while typing ([f49f063](https://github.com/ChristopherVR/ooxml/commit/f49f063a1a43d762e70069879acd6df9a2203890))
- **pptx:** Mark a host's findings in the text box being edited ([b3f8a45](https://github.com/ChristopherVR/ooxml/commit/b3f8a459e7e51433a89f3769ed7ecbb48922f21e))
- **visio:** Draw custom line patterns, fill patterns and line ends ([0699d19](https://github.com/ChristopherVR/ooxml/commit/0699d195b8280ae2cb6ea8967e351549f5ecb5b3))
- **pptx:** Record a narration for each slide while the show runs ([59ce406](https://github.com/ChristopherVR/ooxml/commit/59ce4069c207720aa4ae49f964d3b575c11f17bc))
- **pptx:** Clear recorded timings and narrations from the Record tab ([5e6741a](https://github.com/ChristopherVR/ooxml/commit/5e6741aaf398f442ed107297fb035f8d4d5228ee))
- **pptx:** Record a narration in every binding, also on phones ([ffd5fe8](https://github.com/ChristopherVR/ooxml/commit/ffd5fe8633c2419d655e886714776f5dbefaba76))
- **pptx:** Record the camera into the frame of a cameo ([58d9553](https://github.com/ChristopherVR/ooxml/commit/58d955382a8081894825f7b38f4e134388f6e010))
- **pptx:** Let a host keep the microphone out of the slide show ([108dd5f](https://github.com/ChristopherVR/ooxml/commit/108dd5f66a97baf19fc717d11091ed1e2d924350))
- **ui:** Resize word table columns and rows with the mouse ([123af7a](https://github.com/ChristopherVR/ooxml/commit/123af7a2e322cb11d5cd306e207c12d3e6f1cc05))
- **ui:** Edit right-to-left tables in the word editor ([b101891](https://github.com/ChristopherVR/ooxml/commit/b1018919c801c36f883cbae18a921fe3d47c8744))
- **ui:** Keep the borders, widths and spacing of pasted word tables ([f303398](https://github.com/ChristopherVR/ooxml/commit/f303398d926be72cceee96abca4c926ab4cd5c28))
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
- **ui:** Create and edit embedded objects in Word and Excel ([443426d](https://github.com/ChristopherVR/ooxml/commit/443426d782ab87420744be220eb6f97d91ee8b36))
- **pptx:** Create and edit embedded objects in every binding ([4638584](https://github.com/ChristopherVR/ooxml/commit/4638584bd2cfdd71e78c22cfa26adba44b01ecb2))
- **ui:** Say when a new Excel object is not shared or is refused ([5e37e35](https://github.com/ChristopherVR/ooxml/commit/5e37e35a39602fc8a82069a75b27481e3fba5b57))
- **ui:** Group pictures and charts in a shared workbook ([639129b](https://github.com/ChristopherVR/ooxml/commit/639129be74a287b1f3eac2c1a4e8d02c61c95613))
- **pptx:** Save a shared deck complete without its file ([1438078](https://github.com/ChristopherVR/ooxml/commit/1438078f4ff37b372d04d4570f85ab2dab521b4f))
- **visio:** Show the blur, sharpening and denoising of a picture ([ffe3adc](https://github.com/ChristopherVR/ooxml/commit/ffe3adc4d2ceba1aea12ad63382170f660728e23))
- **ui:** Redesign the cloud file browser and its dialogs ([e2fa1bd](https://github.com/ChristopherVR/ooxml/commit/e2fa1bd3dabe9c11683ab0e02b552efc65b1eb75))
- **visio:** Scale the width of letters by Char.FontScale ([fc410eb](https://github.com/ChristopherVR/ooxml/commit/fc410ebdfd9b88ec19560c249b8e8307e967cfdc))

### Bug Fixes

- **pptx:** Rasterize PNG fallback when pasting or inserting SVG images ([85359ba](https://github.com/ChristopherVR/ooxml/commit/85359ba36fb3e40e89b8238a082a5219b139599a))
- **pptx:** Include pending speaker notes in shared-session owner write-back ([9827ab2](https://github.com/ChristopherVR/ooxml/commit/9827ab2d0c429b79bdf690de13e15d908a353df3))
- **docx:** Render m:nor equation runs in paragraph or own font in editing view ([587fbd5](https://github.com/ChristopherVR/ooxml/commit/587fbd575bd55aa68dd22df515e256c49f00d83f))
- **visio:** Apply Text dialog character properties at caret to next typed text ([8220b13](https://github.com/ChristopherVR/ooxml/commit/8220b131e7810db9b7800eb684ad66c86ea27043))
- **pptx:** Catalog Slide Show options group and hide empty Slide Show tab ([2d71244](https://github.com/ChristopherVR/ooxml/commit/2d71244bbe6632937926b6065e4255dedb6379e4))
- **pptx:** Parse p:cBhvr/@accumulate into PptxAnimationBehavior ([120d911](https://github.com/ChristopherVR/ooxml/commit/120d911f59d70c43f86eedf0ab9a9d9c1fcea598))
- **visio:** Say that text dialog fonts apply to the text typed next ([0250c82](https://github.com/ChristopherVR/ooxml/commit/0250c82e04135d0719c3c3f23f1b40e8c60209ec))
- **ui:** Size the ruler markers with design tokens ([d413c1d](https://github.com/ChristopherVR/ooxml/commit/d413c1d9595f9bfbe8df7a16cf53daec2f657fb3))
- **collab:** Wait for server sync confirmation before seeding shared Word rooms ([5e5b66a](https://github.com/ChristopherVR/ooxml/commit/5e5b66af1df4514ceddc0f277c70ea406c7fd2c7))
- **pptx:** Use the shared select for animation behaviour fields ([4c537c0](https://github.com/ChristopherVR/ooxml/commit/4c537c045d762810a321c0fc6882095b992fc56b))
- **diagram:** Apply labelPainter in legacy SmartArt family interpreter ([6f11ae6](https://github.com/ChristopherVR/ooxml/commit/6f11ae6d4a9f47c0e610c2e9ca35f28700f43710))
- **pptx:** Make Show Media Controls work in every binding's slide show ([f2d6805](https://github.com/ChristopherVR/ooxml/commit/f2d68055571c278434cb679312f9dacef3b77972))
- **docx:** Keep a theme-shaded paragraph in its place ([173bc72](https://github.com/ChristopherVR/ooxml/commit/173bc72f918fa60c0f7bb44bceceb03c8e406ca4))
- **drawingml:** Keep level and upright custom connector paths ([a50a985](https://github.com/ChristopherVR/ooxml/commit/a50a98585d3dcd012db77f1a876845849de88dfb))
- **docx:** Draw theme-coloured icons in a document without a theme ([2e503ec](https://github.com/ChristopherVR/ooxml/commit/2e503ec239330edb87f135388f197d92f627b1b3))
- **pptx:** Let the tab key follow reordered format pane sections ([e472f62](https://github.com/ChristopherVR/ooxml/commit/e472f62b7bcfc6cbd9a1109902f62d146e49a67d))
- **pptx:** Let a toggle switch off beside a locked element ([6fd59f5](https://github.com/ChristopherVR/ooxml/commit/6fd59f5ba035ea11680283b818a6da889b5882ce))
- **xlsx:** Move the headings when an open sheet turns round ([1a78c75](https://github.com/ChristopherVR/ooxml/commit/1a78c75cbc001ade791d200a1861f74eb33578ea))
- **xlsx:** Put cell text at the side Excel does ([c1ef1bb](https://github.com/ChristopherVR/ooxml/commit/c1ef1bbe625166b4753f0e1ebd85cba7b365073c))
- **ui:** Scroll windows of different directions to the same columns ([3a8c257](https://github.com/ChristopherVR/ooxml/commit/3a8c25701788b57c12efac36a847657d675fd4e2))
- **ui:** Place the accessible active cell of right-to-left sheets ([ea69828](https://github.com/ChristopherVR/ooxml/commit/ea6982815864942f841ef0a30eab8bb441aa76c3))
- **ui:** Print the indent of right-aligned cells at the right ([fdef98a](https://github.com/ChristopherVR/ooxml/commit/fdef98a5b7096166c3f99586780ee1263114fa7b))
- **ui:** Keep Page Layout view out of the direction of its page ([61afecf](https://github.com/ChristopherVR/ooxml/commit/61afecf8f76d617aa8316772d775c140ff045622))
- **ui:** Print the start of cut off text at the side it is at ([1a81cfe](https://github.com/ChristopherVR/ooxml/commit/1a81cfee931420c1aa1a7fae1e0ab47b9b4afea5))
- **ui:** Withdraw macro consent when the host blocks the file ([7959b32](https://github.com/ChristopherVR/ooxml/commit/7959b32d6f4bc5147e4168c29d7605fb760514e5))
- **xlsx:** Keep linked macros to what the user was asked ([463eb81](https://github.com/ChristopherVR/ooxml/commit/463eb8156c1c92ee297b502baf7384c0706cbf87))
- **xlsx:** Run one macro at a time and save only between macros ([faa9e72](https://github.com/ChristopherVR/ooxml/commit/faa9e729441a2f1ddd7123123e3a6131a73cf54e))
- **pptx:** Keep the unread dot off the slide preview's corners ([f0efc5e](https://github.com/ChristopherVR/ooxml/commit/f0efc5e677cef4507ce4be861ffe7acb0b48c990))
- **ui:** Keep open and pressed buttons legible in contrast themes ([e8741ec](https://github.com/ChristopherVR/ooxml/commit/e8741ec320dabd82e9b066e975d2a4f093081681))
- **ui:** Count read comments after the expired ones are gone ([66ca87d](https://github.com/ChristopherVR/ooxml/commit/66ca87d0cea5612193f3968e671b660185d74713))
- **pptx:** Open the ink menu above a collapsed ribbon group ([a26c9ac](https://github.com/ChristopherVR/ooxml/commit/a26c9acc5e6a7e31f0d876475af2a308847c6def))
- **pptx:** Keep the comment count clear of the close button ([594599a](https://github.com/ChristopherVR/ooxml/commit/594599a946cc4c02d7181d012b34fb027c6172a3))
- **ui:** Ask again for the read-mark store after a failed load ([b59781a](https://github.com/ChristopherVR/ooxml/commit/b59781afcf9096f002e89ab9419e315668520443))
- **docx:** Store no document from the middle of a macro ([7c5a923](https://github.com/ChristopherVR/ooxml/commit/7c5a9232b187a704a4f3d6dd987067dc6e7fe13d))
- **visio:** Store no drawing from the middle of a macro ([16f691e](https://github.com/ChristopherVR/ooxml/commit/16f691e9ba21e0fae189c01b929e758c54f76041))
- **pptx:** Store no presentation from the middle of a macro ([ff717cf](https://github.com/ChristopherVR/ooxml/commit/ff717cf3eed3da47989e560f285f726715928ff6))
- **docx:** Keep the formatting where a paragraph is dropped ([cd8177f](https://github.com/ChristopherVR/ooxml/commit/cd8177f02b37420c3f175f8fb4209493893f54f9))
- **ui:** Keep test helpers out of the package and retry the read store ([56f2e10](https://github.com/ChristopherVR/ooxml/commit/56f2e10f06bfb1693c036ada3f78d0d9d96f4de4))
- **pptx:** Give a bullet without its own colour the colour of its text ([774a18c](https://github.com/ChristopherVR/ooxml/commit/774a18cd1c9810d3dbfaef35d61f18eeb1e18429))
- **pptx:** Keep live captions clear of the toolbar and the notes ([08465b6](https://github.com/ChristopherVR/ooxml/commit/08465b6e6ccc743a7f2205211b7594405ff26ebb))
- **pptx:** Stop live captions for good when they are turned off ([6192a22](https://github.com/ChristopherVR/ooxml/commit/6192a22afd01561245394aa9e222b117c2bebb71))
- **pptx:** Keep live captions as the presenter set them ([1194d4e](https://github.com/ChristopherVR/ooxml/commit/1194d4edc5b6d1e7990df228df5cba43ddf63e1b))
- **pptx:** Let go of audience decks that are never shown ([35aaa8d](https://github.com/ChristopherVR/ooxml/commit/35aaa8d0ea4035a2d7ff22404b66db44d65262cd))
- **pptx:** Keep a show on its slides when others change the deck ([eb1bdd9](https://github.com/ChristopherVR/ooxml/commit/eb1bdd907ec8540da752609ad24c81328afc1216))
- **pptx:** Keep notes typed in Presenter View when the deck changes ([037a35c](https://github.com/ChristopherVR/ooxml/commit/037a35cb7ef715116f22e9d25977ff3c2c64ad45))
- **pptx:** Focus the question that follows a full-screen show ([16c28a3](https://github.com/ChristopherVR/ooxml/commit/16c28a3d48f9e7a26e66333fd9ffd4036a479e26))
- **pptx:** Keep an audience window out of the live state ([4b18edd](https://github.com/ChristopherVR/ooxml/commit/4b18eddb6b178ceb8dbb7901b8aba41464b2b776))
- **diagram:** Rebuild SmartArt after two edits in quick succession ([e3a9f89](https://github.com/ChristopherVR/ooxml/commit/e3a9f89aec1cab4ee27348a470af63387aa76e1e))
- **pptx:** Keep SmartArt pictures when Angular changes the style ([df42afc](https://github.com/ChristopherVR/ooxml/commit/df42afc42e4b3458268a4a27fc436d221b75aef8))
- **diagram:** Move SmartArt shapes on the slide and in the file ([cc23735](https://github.com/ChristopherVR/ooxml/commit/cc23735db42acbeb2788ef529be9649aed754c87))
- **pptx:** Wait for the SmartArt layouts before switching layout ([cdbd757](https://github.com/ChristopherVR/ooxml/commit/cdbd7576cb65d2ffc703e473409e84f0e7cb3ed7))
- **xlsx:** Ask double-click handlers in the page layout view ([4373d48](https://github.com/ChristopherVR/ooxml/commit/4373d48531b673163c6b9fe901dda5c6c9534502))
- **xlsx:** Draw a handler's edit before page layout editing starts ([9e9491f](https://github.com/ChristopherVR/ooxml/commit/9e9491fb61e68fad7347380d4fb017b6bfe6d026))
- **docx:** Save a shared document whatever a co-author sent ([c40607d](https://github.com/ChristopherVR/ooxml/commit/c40607df341f5231dff03f742b137ac2c80ea78e))
- **docx:** Run table commands from the ribbon while sharing ([6fb7a3c](https://github.com/ChristopherVR/ooxml/commit/6fb7a3c030dc61ca225630b4294f74c43b71b759))
- **docx:** Keep shared notes and headers whole when they are merged ([337ca9c](https://github.com/ChristopherVR/ooxml/commit/337ca9cd3745b609025538a4b7d4a71b8748f680))
- **docx:** Save a shared table that has no cell left ([61eee51](https://github.com/ChristopherVR/ooxml/commit/61eee511a96a97fe9055e2ca51ec7db9d72d8dae))
- **docx:** Track rows and columns that are changed while sharing ([93b346f](https://github.com/ChristopherVR/ooxml/commit/93b346f3fad91b474545b722ec016f1157393e58))
- **ui:** Keep a right-to-left name apart from its address ([c51ccd2](https://github.com/ChristopherVR/ooxml/commit/c51ccd2f67f8471b143addbd0f95f4d37f8cfbab))
- **ui:** Put the caret in the nearest cell on a click between cells ([52196f5](https://github.com/ChristopherVR/ooxml/commit/52196f563e74eb08b77adc19ee3a0fcb00e36ca0))
- **ui:** Say why cell spacing is off for a table in a header ([65e576e](https://github.com/ChristopherVR/ooxml/commit/65e576e07d60952a5d64c0e5cddb386792f53ac4))
- **visio:** Draw no line for a shape without geometry ([a65e8fd](https://github.com/ChristopherVR/ooxml/commit/a65e8fd37b8f20517774915ad8df9d3afd424498))
- **pptx:** Read stored summary zoom objects by position when saving ([dc0d2f6](https://github.com/ChristopherVR/ooxml/commit/dc0d2f68054464fc4c8b245b878924c60ff89f54))
- **pptx:** Wrap SmartArt labels by the widths of their font ([acde8f2](https://github.com/ChristopherVR/ooxml/commit/acde8f2c0712f85452fee050ea9e6e2f3fa1627a))
- **pptx:** Make the keys of a show work in Presenter View ([bed1086](https://github.com/ChristopherVR/ooxml/commit/bed1086895fce37df561a55291574fdac3a274ae))
- **pptx:** Leave out Designer diagrams that would lose lines ([30e9944](https://github.com/ChristopherVR/ooxml/commit/30e994459bb1e327ddf9b6267ad54a61fac9354b))
- **pptx:** Keep Designer text off shapes the layout draws ([a67f618](https://github.com/ChristopherVR/ooxml/commit/a67f6186f564e5bd17893553df7b9bd0b9287912))
- **pptx:** Let the Format pane take over from Designer ([a36467b](https://github.com/ChristopherVR/ooxml/commit/a36467b9eed378fcd3c74e58a2232f8f1301e59d))
- **pptx:** Let Comments and Selection take over from Designer ([a268b75](https://github.com/ChristopherVR/ooxml/commit/a268b75d3231aaefa51f5c7f24881e8533123bdd))
- **pptx:** Share the keys of Presenter View with its controls ([d291639](https://github.com/ChristopherVR/ooxml/commit/d2916397f81078c7b1cd4bccfd1ef4a495511739))
- **pptx:** Ask Designer's provider once and hold to its answer ([487d875](https://github.com/ChristopherVR/ooxml/commit/487d8754599164e183aae82c1799537acfca79ad))
- **pptx:** Keep Designer in step with saves, typing and focus ([4273817](https://github.com/ChristopherVR/ooxml/commit/4273817e440cef647b905cff020c6a1058541d29))
- **ui:** Paint a picked person right in forced colours ([37acc2e](https://github.com/ChristopherVR/ooxml/commit/37acc2ea6c9455e0f33d7f699c6127e532d573dd))
- **xlsx:** Raise no Calculate event for formats and sizes ([99b0329](https://github.com/ChristopherVR/ooxml/commit/99b0329fab82800cf2c450f3fc3b8df45650a3dd))
- **ui:** Cover the whole table with a block decoration in Word ([a798b12](https://github.com/ChristopherVR/ooxml/commit/a798b121aa0a0b513634661306ac152aa32faae6))
- **speech:** Judge a rehearsal only by what was heard ([51f4ca3](https://github.com/ChristopherVR/ooxml/commit/51f4ca3c4a9d98a994ded72538d28f77af2f184f))
- **pptx:** Stop listening whenever nobody rehearses ([4a14e8f](https://github.com/ChristopherVR/ooxml/commit/4a14e8fab5342755693e3d2c6d43ef77e8355d76))
- **ui:** Keep the keyboard in the Word document after a click on Save ([616dbe5](https://github.com/ChristopherVR/ooxml/commit/616dbe59731117dc8f9d725954f8a0c5c9c07d58))
- **pptx:** Show the focus of an applied idea in forced colours ([e62281a](https://github.com/ChristopherVR/ooxml/commit/e62281aeec8c27d3e5a4f5ac5e670e7752c5fb5a))
- **docx:** Keep what is drawn over print layout in place on zoom ([bed08b8](https://github.com/ChristopherVR/ooxml/commit/bed08b8c0da448097947bd660142907c769dbc10))
- **docx:** Replace exactly the marked letters with a suggestion ([1061cc0](https://github.com/ChristopherVR/ooxml/commit/1061cc0b612fb73615ed305899329d0988f8d796))
- **ui:** Give menus the text colour of the viewer's theme ([531c349](https://github.com/ChristopherVR/ooxml/commit/531c3492455fe5f5342879af01fc5ffd368e2f85))
- **pptx:** Send only text whose runs are known to be checked ([230edba](https://github.com/ChristopherVR/ooxml/commit/230edbae3a79d84d124bff81b64f66ec846dbf79))
- **pptx:** Place reflections as powerpoint does everywhere ([52d54cf](https://github.com/ChristopherVR/ooxml/commit/52d54cf355cba224fb6568a0917d3bf167ded041))
- **xlsx:** Compute and write pivot options as excel does ([0a48b61](https://github.com/ChristopherVR/ooxml/commit/0a48b61389881ba7e4fceae50946536ab1fa364b))
- **xlsx:** Filter, sort, freeze and tint as measured in excel ([8503a93](https://github.com/ChristopherVR/ooxml/commit/8503a9366cc20e9c09a0ef68c5643361d8775c83))
- **xlsx:** Ask before shift up deletes whole filtered rows ([c820789](https://github.com/ChristopherVR/ooxml/commit/c8207898c15340d9b88a29d5bbb8049d9fbe6167))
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
- **visio:** Keep group shadows right around turned and hidden members ([e3ece7d](https://github.com/ChristopherVR/ooxml/commit/e3ece7dbcc8e2d5d6e20d58c0e7e8adc28de0b27))
- **visio:** Lay text lines out as visio does ([a278ae4](https://github.com/ChristopherVR/ooxml/commit/a278ae44b1aa09efa585adbcfe61e607759ef527))
- **visio:** Place superscript and subscript as visio does ([9282686](https://github.com/ChristopherVR/ooxml/commit/9282686cdcfb7dd6e3971bc4dd1d1b10d169c412))
- **visio:** Bound custom patterns and place them as visio does ([31d2079](https://github.com/ChristopherVR/ooxml/commit/31d207982a233c8834acb1105a8a24da9f917cc5))
- **visio:** Follow visio in right-to-left, asian and cased text ([181ad15](https://github.com/ChristopherVR/ooxml/commit/181ad15f8f1eaa7c9d1f832315187d523f4852e8))
- **pptx:** Keep a timed show going after an animation build ([9e9fb61](https://github.com/ChristopherVR/ooxml/commit/9e9fb614ba7fd00cf14f85fd462a679c6436d32a))
- **pptx:** Draw the outline and the shadow of a video ([33dc237](https://github.com/ChristopherVR/ooxml/commit/33dc237de15f872d3ed8724c73801894a319f5fa))
- **pptx:** Keep a timed slide for its whole time, not once per effect ([e71ec77](https://github.com/ChristopherVR/ooxml/commit/e71ec77b5bac80eced3fce731ddc74905c23a45b))
- **pptx:** End a recording when another presentation is opened ([042f572](https://github.com/ChristopherVR/ooxml/commit/042f572223be441d61ce8afe92e68e8dd1d3bff0))
- **pptx:** Keep a camera clip while others edit the presentation ([c868c82](https://github.com/ChristopherVR/ooxml/commit/c868c828e388fa46505608265d8fc7686a2fd8d5))
- **pptx:** Open the screenshot picker after a slow first load ([344416d](https://github.com/ChristopherVR/ooxml/commit/344416d7ebb3fb325c5097fbd9abe7aa6f0d187f))
- **visio:** Keep the space where centered text wraps ([601b8a3](https://github.com/ChristopherVR/ooxml/commit/601b8a3a744271feb79232f75f4dad953535fb17))
- **ui:** Move up and down in the column of a word table ([8e92553](https://github.com/ChristopherVR/ooxml/commit/8e92553a4c478ac5d9b02602e486deb3e9c2657f))
- **ui:** Keep word tables whole when columns are edited beside merges ([901d7f2](https://github.com/ChristopherVR/ooxml/commit/901d7f2290a952af4555431f5c821e9e66ba32c2))
- **docx:** Keep pasted tables in their cell and save edits to them ([1a0fbf9](https://github.com/ChristopherVR/ooxml/commit/1a0fbf9bd3c6015e9d68f380621966599b272053))
- **docx:** Save cell shares and shading again after undoing an edit ([5e9bab9](https://github.com/ChristopherVR/ooxml/commit/5e9bab926b85e847d868e02392424a68ee1844cc))
- **docx:** Save no table row that co-authors left without cells ([f02d7fa](https://github.com/ChristopherVR/ooxml/commit/f02d7faab0634d09d56d4bd557234a269c0fe966))
- **docx:** Track the deletion of commented text ([300f415](https://github.com/ChristopherVR/ooxml/commit/300f4159f64d0af68f1f8fb2aeed7fb466e5d81d))
- **docx:** Resolve tracked changes in merged and nested tables ([f828950](https://github.com/ChristopherVR/ooxml/commit/f828950a94fad6105b366abae13439b6872ed392))
- **docx:** Resolve a tracked break before a table ([b23d11f](https://github.com/ChristopherVR/ooxml/commit/b23d11fd49601480f61a62b3a0e0f0b1e654269e))
- **docx:** Go on with a drag when a co-author types ([71ca9d2](https://github.com/ChristopherVR/ooxml/commit/71ca9d2f80fc153f3469a6fe95b1ecfe18701ca0))
- **docx:** Take paragraphs in cells of tables with merged cells ([a71c925](https://github.com/ChristopherVR/ooxml/commit/a71c9252784cbd7d845eccd30cc1ea8ba7778923))
- **docx:** Keep the cells of a table when text is deleted across them ([3f2b6b8](https://github.com/ChristopherVR/ooxml/commit/3f2b6b803c660a7b5426a00ad222f6f74faa5209))
- **docx:** Paste at most twenty tables in each other ([fb37602](https://github.com/ChristopherVR/ooxml/commit/fb376029c113dfeb2a4d65eb51a283593ae9235e))
- **docx:** Keep the cells of tables in headers and notes ([4780b47](https://github.com/ChristopherVR/ooxml/commit/4780b4778a7f9c473d68e410d7dbe121a17ae84f))
- **i18n:** Spell a word in the narration texts as elsewhere ([fe0fa58](https://github.com/ChristopherVR/ooxml/commit/fe0fa58fe07c8907046247cb0a4b484a9a1e652f))
- **docx:** Keep the cell that a selection only reaches ([102b1e7](https://github.com/ChristopherVR/ooxml/commit/102b1e76be1925683c3f88aa11adef1c39d20538))
- **ui:** Take all rows of a merged cell selected as a whole ([77a26d5](https://github.com/ChristopherVR/ooxml/commit/77a26d5ccab13e9982a1e6c3b7a1c766fb32135d))
- **docx:** Keep a table whole when enter is pressed twice in a cell ([ca390fc](https://github.com/ChristopherVR/ooxml/commit/ca390fc182b67e2cc8e19c849be451882caf3d97))
- **ui:** Put the caret where a click on a table border lands ([79b710a](https://github.com/ChristopherVR/ooxml/commit/79b710aa5db7b36bc559cd5ad61e85faf1185827))
- **ui:** Place a click on a table line by whole pixels ([520665e](https://github.com/ChristopherVR/ooxml/commit/520665e3f0a7500628fe1ae4617f80dd0ecc9d5a))
- **docx:** Do not search for room at a wrap point far off the page ([5e4fe5f](https://github.com/ChristopherVR/ooxml/commit/5e4fe5f86efdecdda96477cc34f52cdd01d71ac0))
- **docx:** Refuse wordart and wrap points in protected documents ([a4d0ad6](https://github.com/ChristopherVR/ooxml/commit/a4d0ad611b8e44c6cd774a6d25f4b64c1c3f2374))
- **docx:** Keep typing of others after undo beside a deleted picture ([5df7321](https://github.com/ChristopherVR/ooxml/commit/5df7321e4967b2d240e0003ac0ad11d030b5b94c))
- **docx:** Keep wordart edits when somebody changed it meanwhile ([67d38fc](https://github.com/ChristopherVR/ooxml/commit/67d38fced085aacc669e55fa3ceb40b6b945be72))
- **docx:** Keep a selected picture untinted in forced colours ([a7efe05](https://github.com/ChristopherVR/ooxml/commit/a7efe05d928caa12fb582a72b1d7a13d260ada50))
- **docx:** Take end and the arrow keys to the text just typed ([29dcec0](https://github.com/ChristopherVR/ooxml/commit/29dcec020579f7fa61787e9958305d722ce7ae7c))
- **pptx:** Keep words whole that two people change in a shared text ([d2c438f](https://github.com/ChristopherVR/ooxml/commit/d2c438f0a992a914b75ed2bc4550715c281aa154))
- **pptx:** Take typed words along when a text becomes SmartArt ([c20ae01](https://github.com/ChristopherVR/ooxml/commit/c20ae014a5918b520391fad8a91b73a7ec5eb290))
- **pptx:** Keep words whole in the host sessions of React and Svelte ([12257e6](https://github.com/ChristopherVR/ooxml/commit/12257e61645d483cc03b58ea47a1d64449d37fab))
- **pptx:** Decide between two versions of a word once one is typed ([6c80890](https://github.com/ChristopherVR/ooxml/commit/6c80890f14d43ea6b9ce406e8106c03e8ea5605f))
- **pptx:** Open a shared session although its words cannot be watched ([edc59e3](https://github.com/ChristopherVR/ooxml/commit/edc59e3b62d0e545b1db398ca525e818f526d2cf))
- **ui:** Keep the caret behind the letter typed last in a shared text ([01698fc](https://github.com/ChristopherVR/ooxml/commit/01698fc3afd545f70279a600c69e6c135e499ec6))
- **docx:** Bring notes and what else copied text names along ([b113b01](https://github.com/ChristopherVR/ooxml/commit/b113b0100eb4d4ad405d49a87f78439f893a8adc))
- **docx:** Keep a section break behind the paragraph it ends ([4e0fdd6](https://github.com/ChristopherVR/ooxml/commit/4e0fdd6b1d331674f6cb3db923e2332ca06473f2))
- **docx:** Keep waiting pastes in order and say what did not load ([16c7cf8](https://github.com/ChristopherVR/ooxml/commit/16c7cf86b84aa74468bebd7a1cbd3e8bea53872b))
- **docx:** Bring the styles of a pasted text box along ([64c383d](https://github.com/ChristopherVR/ooxml/commit/64c383d400f9e8b1f866480571573eacb73726ff))
- **docx:** Refuse copied comments that could not be saved ([e21b5b7](https://github.com/ChristopherVR/ooxml/commit/e21b5b717ad3f97c0aade2e38196b2f0313beea6))
- **docx:** Open one picker on a double click, and offer recovery ([d4808fe](https://github.com/ChristopherVR/ooxml/commit/d4808fe3defe18ac78b12e8e169d60366310e228))
- **docx:** Keep the cells that a table is pasted over ([15422ae](https://github.com/ChristopherVR/ooxml/commit/15422aee6a18eb0c8baf087a31a30e2a416366b0))
- **docx:** End a cell with a line after a table pasted over it ([f2f9716](https://github.com/ChristopherVR/ooxml/commit/f2f97164ce3cff0102dbfcbc4ce93d1609e0c849))
- **collab:** Keep a note whose text someone else has moved when undoing ([883dd69](https://github.com/ChristopherVR/ooxml/commit/883dd691b0efc1004351ba6a08e3fe76b27056c1))
- **docx:** Report a field update whose code does not load ([bf26a36](https://github.com/ChristopherVR/ooxml/commit/bf26a3676805824756ee81c593cb80003b037004))
- **docx:** Paste wordart and text boxes that word made ([291bfd0](https://github.com/ChristopherVR/ooxml/commit/291bfd0949c59c9ac1e96509d0234e38c0369c27))
- **docx:** Put smartart back where it is pasted after a cut ([96ea740](https://github.com/ChristopherVR/ooxml/commit/96ea74071ee352f4bbd5c26acaf59832d4d580ab))
- **ui:** Keep the recovery offer loaded with the editor ([7b9eba0](https://github.com/ChristopherVR/ooxml/commit/7b9eba016100343bc93a2b01a62f14e2ce25594f))
- **pptx:** Open the session of a host without waiting for more code ([f2ccf94](https://github.com/ChristopherVR/ooxml/commit/f2ccf94365121cbd591140b024cdaa44de382d28))
- **visio:** Give pictures the colours of Visio 16 ([f1a54d7](https://github.com/ChristopherVR/ooxml/commit/f1a54d742e2e6ebb603cd2fc1f73f5fe5530f7be))
- **visio:** Take each Asian letter's height from the font it is in ([40fadc0](https://github.com/ChristopherVR/ooxml/commit/40fadc0fef7d98b6ed96d41577ff5d15b291e487))
- **visio:** Cut raised text only where its size changes ([2f7e70f](https://github.com/ChristopherVR/ooxml/commit/2f7e70f3838374fd8cac246fee3a41a841b26e6a))
- **visio:** Set initial capitals before a text is broken into lines ([659910e](https://github.com/ChristopherVR/ooxml/commit/659910eec7cb6426806bb00991b26ab2fe6f5090))
- **visio:** Read formatting from the shape, not from its layer color ([f564d77](https://github.com/ChristopherVR/ooxml/commit/f564d77c05995f1a16ce1153268898e1a20944c3))
- **visio:** Join the underline of raised letters to those beside them ([90f146f](https://github.com/ChristopherVR/ooxml/commit/90f146f96363f8533200cf0936053c864259f52d))
- **visio:** Paint group glows and reflections around all members ([eb9de66](https://github.com/ChristopherVR/ooxml/commit/eb9de66fc22797d41db6c0eba0a5f7ad605e595f))
- **visio:** Keep the light of a bevel in its reflection ([92e0c7b](https://github.com/ChristopherVR/ooxml/commit/92e0c7b4af9a32cbd4597e9fbba90a6b2db0c238))
- **visio:** Paint large group glows fast and shadow whole groups ([f8d676e](https://github.com/ChristopherVR/ooxml/commit/f8d676eaa3a07f17a2fc44fa7546bcd3ae10950f))
- **visio:** Give a page the same svg file each time it is exported ([3e2adae](https://github.com/ChristopherVR/ooxml/commit/3e2adaec9b5e5248608a16e56a302a0db5ced93e))
- **docx:** Paste a simple field of another page as its text ([378fdd3](https://github.com/ChristopherVR/ooxml/commit/378fdd36aff3886bb83cde9368d1e152cad8f4ff))
- **docx:** Keep a section break when text is joined to it ([6b402d2](https://github.com/ChristopherVR/ooxml/commit/6b402d2ad85b390f39658e9f4b2bd9f95aafc7e6))
- **ui:** Select an embedded object with a right click in Word ([9c52b77](https://github.com/ChristopherVR/ooxml/commit/9c52b775134d15cd55190eed9332e81b3d7e3882))
- **ui:** Keep the file of an embedded object that is copied in Word ([b27b300](https://github.com/ChristopherVR/ooxml/commit/b27b3004775a6f0e17609dfdbb1a1921c92de167))
- **ui:** Say when an embedded file in Excel cannot be opened ([0843147](https://github.com/ChristopherVR/ooxml/commit/0843147da4f461354de4c38f5aa97d4fb4d022bc))
- **ui:** Keep Insert Object working while others edit the document ([29d9fb9](https://github.com/ChristopherVR/ooxml/commit/29d9fb930215555acdfce73a0098394eb9f642a2))
- **ui:** Store edits of a workbook that is too large to be drawn ([34d3567](https://github.com/ChristopherVR/ooxml/commit/34d3567db1c4002783f899476f8b3753b97dff59))
- **xlsx:** Say when an edited object does not reach collaborators ([5048ab2](https://github.com/ChristopherVR/ooxml/commit/5048ab2216cdeef32fab26489126fbae6c576968))
- **pptx:** Keep the notices of a room when a deck loads ([bb2625c](https://github.com/ChristopherVR/ooxml/commit/bb2625c67d0f04c2e5a812b8ff13c601079daa04))
- **pdf:** Place clip paths that have a transform ([d10f2e4](https://github.com/ChristopherVR/ooxml/commit/d10f2e461f27e0677ba7b16f7de97ab8e3e8ca01))
- **visio:** Keep thin lines of metafile pictures a pixel wide ([15edebd](https://github.com/ChristopherVR/ooxml/commit/15edebd755a8b99b76a4a9066a91c98ca089be84))
- **visio:** Dash and measure thin lines as visio does ([627b5cb](https://github.com/ChristopherVR/ooxml/commit/627b5cb8bb289b24f1abeb9316c48c47a4f36dd3))
- **visio:** Keep the colours of filtered photos and wait in File ([e96e6e5](https://github.com/ChristopherVR/ooxml/commit/e96e6e51aa4418a566b5f067e490031a818f861c))
- **visio:** Leave pictures with a palette as they are when denoising ([8d371c4](https://github.com/ChristopherVR/ooxml/commit/8d371c497b82726e98db83cede5a49e22d85bc36))
- **visio:** Keep room for glows on a page with many soft shadows ([5ea85b9](https://github.com/ChristopherVR/ooxml/commit/5ea85b90373230c1269a6ff42c82ed11f996bda0))
- **visio:** Soften the shadow of a shape with soft edges ([0ad897d](https://github.com/ChristopherVR/ooxml/commit/0ad897d54039e106c5df0905c55bd25adcfceb24))
- **visio:** Cast the shadow of reflections in the shadow of a group ([03bd2e1](https://github.com/ChristopherVR/ooxml/commit/03bd2e14bee38dd1ad97832eb25d04fcb706de0e))
- **visio:** Start a glow around another where that is last seen ([0b0584c](https://github.com/ChristopherVR/ooxml/commit/0b0584c4e2cbd74bf09212e0c2c1056cc39668f3))
- **visio:** Round the glow where a reflection inside it ends ([0d5c966](https://github.com/ChristopherVR/ooxml/commit/0d5c966a1a7f6e98840f81c54712d7266362abc1))
- **visio:** Turn the glow of a group with the group in 3-D ([6cf389b](https://github.com/ChristopherVR/ooxml/commit/6cf389b44f08b6b4823d28a12af4015f815d8ad3))
- **visio:** Draw effects around pictures and text in a pdf as on screen ([4e04fc5](https://github.com/ChristopherVR/ooxml/commit/4e04fc5b12cc5a5de4dd1e5f7442de6028eb785f))
- **visio:** Paint the effects of small groups in webkit too ([cfd8fba](https://github.com/ChristopherVR/ooxml/commit/cfd8fba903379056cad98024fabca78a28b92a09))
- **visio:** Keep the legs of a cut reflection apart in a glow ([7d1c92c](https://github.com/ChristopherVR/ooxml/commit/7d1c92c3413578afc286532767610fdf69324271))
- **visio:** Report effects a pdf page simplifies past its limits ([b72df1f](https://github.com/ChristopherVR/ooxml/commit/b72df1f7e85365107b4a51ed75dfcb4514692006))
- **ui:** Leave the keys to a native dialog on top of the shared one ([c370ad4](https://github.com/ChristopherVR/ooxml/commit/c370ad4983eb968102650c91443575018dee61e6))
- **ui:** Say when cloud files cannot be shown and offer to try again ([d8ee43a](https://github.com/ChristopherVR/ooxml/commit/d8ee43abd9cb337b2150504f17bee164523d5069))
- **ui:** Escape media artwork colours and trim labels in linear time ([e6f52ae](https://github.com/ChristopherVR/ooxml/commit/e6f52aeed267f958c4bcf8465e2884c8e35c67ca))
- **visio:** Cut holes where filled geometry sections overlap ([644b430](https://github.com/ChristopherVR/ooxml/commit/644b430fa2da2b9dd478ac79e54eca82c242a0c6))
- **visio:** Paint the fill of a shape under all of its lines ([886668c](https://github.com/ChristopherVR/ooxml/commit/886668ca3b27540787ac11a9d7b5ff7a23f106a8))
- **visio:** Fill straight across a MoveTo, and cut holes in patterns ([b201392](https://github.com/ChristopherVR/ooxml/commit/b2013926f18ef43efa5e2c8815721a73c78d7579))
- **visio:** Fill around an ellipse as Visio does ([5c1b106](https://github.com/ChristopherVR/ooxml/commit/5c1b106aad4963332313f95a56b31a8d3fea03ad))
- **visio:** Keep holes open in effects, patterns and depth ([3011924](https://github.com/ChristopherVR/ooxml/commit/3011924011ae0c87137b8fd5a5f926b75bf0fcb5))
- **visio:** Bound the cost of solids and of long polylines ([211175d](https://github.com/ChristopherVR/ooxml/commit/211175d15d358250a43fea98d46132bf103cdff9))
- **visio:** Soften the edges of custom patterns in PDF ([e8e4ff7](https://github.com/ChristopherVR/ooxml/commit/e8e4ff749f114d676430cd613178ffc147ada520))
- **visio:** Span gradients over the painted outline ([b239fd7](https://github.com/ChristopherVR/ooxml/commit/b239fd7f1139aa50ce4980f7d68519864a436d9f))
- **visio:** Write equal gradients once and count them once ([54a69c8](https://github.com/ChristopherVR/ooxml/commit/54a69c8d929ab6083c256ef930d3b5162a42554a))
- **visio:** Let only the lines of a hatch cast a shadow ([346afd3](https://github.com/ChristopherVR/ooxml/commit/346afd337649ee80dad854509b9608cc6ccf1267))
- **visio:** Draw the shadow of a hatch without a filter ([c1302a1](https://github.com/ChristopherVR/ooxml/commit/c1302a13acc13fa02536d224ec8cb654ca8a6012))
- **visio:** Span gradients over the sections Visio counts ([d2debe0](https://github.com/ChristopherVR/ooxml/commit/d2debe0f82677aca7d54fd30e8b430cdb82342a1))
- **visio:** Keep the letters of flipped shapes readable ([ab599d1](https://github.com/ChristopherVR/ooxml/commit/ab599d17a2f561283517cf76e08c9e3f0681af33))
- **visio:** Draw fonts that are not installed in Calibri ([b9bb812](https://github.com/ChristopherVR/ooxml/commit/b9bb8120fe946cd4edb0900054ce2c41fb280de0))
- **visio:** Draw a group's own text in front of its members by default ([79f78ce](https://github.com/ChristopherVR/ooxml/commit/79f78ce2b1dca6d04ff5cbde9ecf8322f3f0edfd))
- **visio:** Place bullets and their text where Visio does ([2549d12](https://github.com/ChristopherVR/ooxml/commit/2549d12bc39d454ba6020bf694dabb43895e8d04))
- **visio:** Raise letters of missing fonts as Calibri does ([005d91a](https://github.com/ChristopherVR/ooxml/commit/005d91ad3739beaf5c1b4e04ec564942a2d40cf3))
- **visio:** Keep the glow of scaled text on its letters ([d12099a](https://github.com/ChristopherVR/ooxml/commit/d12099a4b1e70a1e64d4b7ba7633075c1045cba8))
- **visio:** Order and underline lines that mix character scales ([c9f5d41](https://github.com/ChristopherVR/ooxml/commit/c9f5d41d33d4ea6a347974fe401279858cadb245))
- **visio:** Draw more fonts that are not installed in Calibri ([742d2fe](https://github.com/ChristopherVR/ooxml/commit/742d2fe4a361e8496d9792cb2f10d3a33d70e40f))
- **visio:** Order and fill right-to-left lines as Visio does ([601d97a](https://github.com/ChristopherVR/ooxml/commit/601d97a85ddc30d1dac70559df8fc12579202297))
- **visio:** Keep flat shapes on a page full of solids ([6a3a9de](https://github.com/ChristopherVR/ooxml/commit/6a3a9de06d64cb5dd4a921fee0f1b0fbd0c07fef))

### Performance

- **core:** Load the text order of the pdf text layer on demand ([c9ab1f7](https://github.com/ChristopherVR/ooxml/commit/c9ab1f7660cf6462a5a736dc911d403f662b7718))
- **core:** Load pdf gradient regions and text layer on demand ([8ef22c5](https://github.com/ChristopherVR/ooxml/commit/8ef22c5c0c16e56e4381f1dab2f4b6fc1e92f41b))
- **visio:** Load picture, icon and object insertion on demand ([ca34a89](https://github.com/ChristopherVR/ooxml/commit/ca34a8908c08f0faecc30819552f44ff4c8ae93d))
- **pptx:** Load the slide show gate with the live changes ([94033e0](https://github.com/ChristopherVR/ooxml/commit/94033e05c937756c86cb39ac7fa42906a129750e))
- **pptx:** Load the ole editors on demand in every binding ([d6906e2](https://github.com/ChristopherVR/ooxml/commit/d6906e25d95e92a5597705876958c667bfcfc4ac))
- **visio:** Load the page setup dialog when it is opened ([3bd6422](https://github.com/ChristopherVR/ooxml/commit/3bd64223788e267b8b8ef9d87a77b12788960ba1))
- **visio:** Keep 3-D scene and pattern painting out of the main entry ([9d406a4](https://github.com/ChristopherVR/ooxml/commit/9d406a4681f9a344e694d847e5d69ce9c2962752))
- **ui:** Keep the file list of the rtf reader out of the start ([9965c85](https://github.com/ChristopherVR/ooxml/commit/9965c85f6b107ef7e386bf3aedbdcbc8d02f74ab))
- **docx:** Keep the drawing overlays out of the first screen ([96229ad](https://github.com/ChristopherVR/ooxml/commit/96229ad3cc24e48216e2f95ff7a447f9138b3c93))
- **drawingml:** Keep the wordart css beside its other painters ([038eb50](https://github.com/ChristopherVR/ooxml/commit/038eb50caa53159e29bbc68cc3d7000f23a1ac6b))
- **docx:** Load the start of edit wrap points with the mode ([cfd65c3](https://github.com/ChristopherVR/ooxml/commit/cfd65c312fbdc16a0e71f2084247516a51911ef5))
- **docx:** Load the styles of the crop frame with crop mode ([721e01d](https://github.com/ChristopherVR/ooxml/commit/721e01da1d43b87a080d128e6fe7e6584d99c75b))
- **docx:** Load equation translations with their language ([c84d619](https://github.com/ChristopherVR/ooxml/commit/c84d619b2996c59d0f8bce257ed9ebfcb518e6ce))
- **docx:** Load rarely used Word commands on first use ([94463a2](https://github.com/ChristopherVR/ooxml/commit/94463a2ad9386b0ad1a5022d13af336ebf8cfbaa))
- **docx:** Load the paste code from the editor's own chunk ([787d314](https://github.com/ChristopherVR/ooxml/commit/787d314798e5ece46c8d2ab8eef5f0ac2c0fd604))
- **docx:** Read moved drawings apart from the save ([254cbed](https://github.com/ChristopherVR/ooxml/commit/254cbedd8657588662f88dc2886c9f276b7ff660))
- **ui:** Keep the word pickers from splitting a shared module ([b096dff](https://github.com/ChristopherVR/ooxml/commit/b096dff7606aeabab9a569e29020f14e8f8b1dc1))
- **visio:** Load layer properties and page decorations when used ([d3067c2](https://github.com/ChristopherVR/ooxml/commit/d3067c2eb8cddadd5e9680014c81d39d1230a7f1))
- **ui:** Load Word's object and 3D model commands on first use ([c5e227b](https://github.com/ChristopherVR/ooxml/commit/c5e227bc58017cb93e0931f1c63605c30edb4ed7))
- **visio:** Load the png export when it is used ([b6dafc0](https://github.com/ChristopherVR/ooxml/commit/b6dafc06c6e63251b2a2edad10eea6df3a3c86bb))
- **visio:** Load the text dialog when it is opened ([0a250f0](https://github.com/ChristopherVR/ooxml/commit/0a250f085b1e0f46b812870b6ec58526f200934f))
- **visio:** Bundle the picture filter worker without the viewer ([9520d94](https://github.com/ChristopherVR/ooxml/commit/9520d94199394c1bb26bea490cfd1efed1805f9d))
- **ui:** Leave stylesheet comments out of the package ([26a52b4](https://github.com/ChristopherVR/ooxml/commit/26a52b44e0e8ac2f0f1bf33ccab89d4dfcd137e3))
- **visio:** Make the hatch of equal shadows once ([a17cdb1](https://github.com/ChristopherVR/ooxml/commit/a17cdb1b21a095ac7571b8a4335f8f90195a200b))

### Refactor

- **ui:** Share how a write waits for a macro ([b3c7f47](https://github.com/ChristopherVR/ooxml/commit/b3c7f4787e33b75e9366f6a1464945f8f5c7d4e7))
- **pptx:** Let each coach dialog import its own stylesheet ([3e02c44](https://github.com/ChristopherVR/ooxml/commit/3e02c442ca17acc25078cbdcf386bd9759b82554))
- **visio:** Drop the unused group perspective note from pdf export ([5ebcb44](https://github.com/ChristopherVR/ooxml/commit/5ebcb4422547d20555dbb9bfe5df1dcba4c3b99f))
- **docx:** Keep the pasted table readers out of the docx entry ([4eb9d28](https://github.com/ChristopherVR/ooxml/commit/4eb9d288b8c882bb758fbe14f042bb7ae3aa2eec))
- **geometry:** Find the reach of a cubic in one place ([56dd8c0](https://github.com/ChristopherVR/ooxml/commit/56dd8c04d90ac136db688ed37139af0ac4bf34e9))
- **visio:** Keep the arithmetic of group effects in the core ([211c89f](https://github.com/ChristopherVR/ooxml/commit/211c89f79ef143b041d3efa182f4d80e3387670a))
- **visio:** Measure what effects surround in the core ([75e7e8a](https://github.com/ChristopherVR/ooxml/commit/75e7e8ab48a724451832af66c456fc4e12614692))

### Documentation

- **ui:** Name the protected documents that are still checked ([ed9eac0](https://github.com/ChristopherVR/ooxml/commit/ed9eac0e377a623efe1fb7f4d07a937da53b7f81))
- **visio:** List small recoloured pictures missing in webkit ([64fe96b](https://github.com/ChristopherVR/ooxml/commit/64fe96b9198d890219a220c389820a12a0e0354a))

### Testing

- **visio:** Narrow getRootNode to ShadowRoot in proofing tests ([073ffb3](https://github.com/ChristopherVR/ooxml/commit/073ffb38880363f7c642d57a22de6db77c46776a))
- **visio:** Use spaceBefore paragraph property in TextDialogTargets test ([e282799](https://github.com/ChristopherVR/ooxml/commit/e282799d709b9eced3ea3807f3da9acaad24911c))
- **pptx:** Verify applyThemeByPath in a real Yjs room ([44e53ab](https://github.com/ChristopherVR/ooxml/commit/44e53abc812290b1a95dfef1d5f1bd98a7aaf76d))
- **visio:** Expect groups to take connectors glued outside them ([cddc986](https://github.com/ChristopherVR/ooxml/commit/cddc986557f825fc32858c41c4b8624d5d51c97a))
- **pptx:** Repair the tests of the selection commands ([61f500d](https://github.com/ChristopherVR/ooxml/commit/61f500d73f808cb86ffa5be57327095b9d88e133))
- **vba:** Give the macro test book names, merges and live tabs ([d340845](https://github.com/ChristopherVR/ooxml/commit/d340845b43fc3410b53852dd5b89661ba961fbca))
- **pptx:** Follow Designer in the tests around it ([ddf0b71](https://github.com/ChristopherVR/ooxml/commit/ddf0b710c20c58734351dc3e5832ef43d2761c4d))
- **ui:** Give the proofing tests what their test browser lacks ([0031ccd](https://github.com/ChristopherVR/ooxml/commit/0031ccd1b6d3a6f48953fcdaa5f5d5111612c1b4))
- **pptx:** Expect vertical text to be drawn in a vector print ([eab4d5f](https://github.com/ChristopherVR/ooxml/commit/eab4d5f1e36a9f58097c468ac9d3ae88401f8ced))
- **docx:** Let two tests not depend on how fast the machine is ([6bc9eaf](https://github.com/ChristopherVR/ooxml/commit/6bc9eaf7b9a09665a1d4c12ff3cc002f22f27085))
- **pptx:** Cover reset to cameo for all slides ([f765f31](https://github.com/ChristopherVR/ooxml/commit/f765f31375e7b7283895dc56e4c2713d68537648))
- **docx:** Undo beside a deleted picture as it failed ([d850e77](https://github.com/ChristopherVR/ooxml/commit/d850e773f3994abc155f2451c98bff99d42b2dc2))
- **visio:** Expect a printing layer on paper in the vector cases ([01bebd1](https://github.com/ChristopherVR/ooxml/commit/01bebd10979675270c84dc8adb036b8e95d20b26))
- **visio:** Hold joined underlines in the glow of a group ([8a6d17b](https://github.com/ChristopherVR/ooxml/commit/8a6d17b52fa9d2ccc658429ff68a5b73281bc884))
- **docx:** Correct what the copied text tests expect ([1b3092a](https://github.com/ChristopherVR/ooxml/commit/1b3092adaf5b6638cd3bd2070daa5c978fa4250f))
- **pptx:** Let a cancelled narration end before its page goes ([f002e67](https://github.com/ChristopherVR/ooxml/commit/f002e67177fa2489e846785111473300dbe4e47d))
- **pptx:** Wait for narrations outside an expectation ([b71e356](https://github.com/ChristopherVR/ooxml/commit/b71e356f6ab6a378cd7865d96856716fc0aa26a6))
- **ui:** Cover creating and editing embedded objects ([abb64fb](https://github.com/ChristopherVR/ooxml/commit/abb64fbdff05839cf82de503211795c876b4cae6))
- **pptx:** Give the first load of the object editor more time ([4a87e5e](https://github.com/ChristopherVR/ooxml/commit/4a87e5ec4e5ff6b51b1101796a2a7a7d3b2dc079))
- **pptx:** Resolve the internal names of core in every ui test ([83bc8ce](https://github.com/ChristopherVR/ooxml/commit/83bc8ce7f84485de8e59c29f02f5748691867cf8))
- **visio:** Follow the reflection of small groups and its pdf note ([03e59eb](https://github.com/ChristopherVR/ooxml/commit/03e59ebc44bf33ae4a9a0237a8a04d0eb3f9023b))
- **xlsx:** Match acceptance names as text and escape test patterns ([7e20b0f](https://github.com/ChristopherVR/ooxml/commit/7e20b0fe9f10caea6a94f0943491b0c0b615e3fa))

### Build & CI

- Lint for text escapes written into attributes ([027036e](https://github.com/ChristopherVR/ooxml/commit/027036e1b5917e97a64830b9a40a2b8bd80934d4))
- **ui:** Check the moved drawings from their source ([e85e092](https://github.com/ChristopherVR/ooxml/commit/e85e09227dd27df50de58293bff73f0a0946cc2c))

### Styling

- **docx:** Format the picture file of print layout ([684e3b0](https://github.com/ChristopherVR/ooxml/commit/684e3b0c3ce38c46cd40ec915af2458b8e35e280))
- **docx:** Drop an import that the pickers took with them ([5a4ab41](https://github.com/ChristopherVR/ooxml/commit/5a4ab41b6d3f1cdf891038203d727e8c6c13a60b))

### Chores

- **pptx:** Remove unused YjsFactories import in collaboration-sync ([d4ded39](https://github.com/ChristopherVR/ooxml/commit/d4ded398879150b83d8fc639daf3468005fc10f2))

## [3.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.5.0) - 2026-12-25

### Features

- **ui:** Follow a stored document while it is open ([3dfc137](https://github.com/ChristopherVR/ooxml/commit/3dfc137901105cb825c37c64725f299c3725f9bd))
- **site:** Follow onedrive files while they are open ([d5cc530](https://github.com/ChristopherVR/ooxml/commit/d5cc530a6bf2a56758bd98b60a0c2e2ec22de938))
- **ui:** Show and store live changes in the excel editor ([da1071e](https://github.com/ChristopherVR/ooxml/commit/da1071e90bb662f20d66473b647d59e6128e426a))
- **ui:** Show what others store in an open word document ([3882b13](https://github.com/ChristopherVR/ooxml/commit/3882b132ab8365a9d1cad5c4e20abdf42fa5e125))
- **pptx:** Follow the file of the open deck while others change it ([5b17e30](https://github.com/ChristopherVR/ooxml/commit/5b17e30a44aad25b22b2a43b8ded5cad9791eee1))
- **pptx:** Show live changes of the open file in Vue ([e7ca959](https://github.com/ChristopherVR/ooxml/commit/e7ca9597ab16efcd12040c7811eade4e68f04aab))
- **pptx:** Show live changes of the open file in Svelte ([54248e5](https://github.com/ChristopherVR/ooxml/commit/54248e530367ba93efaad53e2aaf6993e1bd1053))
- **pptx:** Show live changes of the open file in vanilla ([69818ec](https://github.com/ChristopherVR/ooxml/commit/69818ec9898a12ea0cb49769a1cf82746da58c33))
- **ui:** Show live changes of an open visio drawing ([485224b](https://github.com/ChristopherVR/ooxml/commit/485224b0a4d2854955e42c901a96123e2c4cbe8f))

### Bug Fixes

- **docx:** Keep the ruler over the page that holds the caret ([0ce5d5a](https://github.com/ChristopherVR/ooxml/commit/0ce5d5ac89bc3da5deea6c0bfe6061c77df6824e))
- **docx:** Show the print layout caret in forced colours ([a2a1052](https://github.com/ChristopherVR/ooxml/commit/a2a1052375f950ba9d94e71e29d3b4ff223417e1))
- **pptx:** Keep the colours of a slide in forced colours ([3a96ab8](https://github.com/ChristopherVR/ooxml/commit/3a96ab8ea34d0d9a3eb481c879480d58c3a935c3))
- **pptx:** Never store the outgoing deck in the file being opened ([2f859e1](https://github.com/ChristopherVR/ooxml/commit/2f859e1f7ada4d89dac90730d2290e710923988b))
- **ui:** Keep the open visio drawing when another one does not load ([f697604](https://github.com/ChristopherVR/ooxml/commit/f697604f84aba33da7a9af715d1dc54e218adb88))
- **pptx:** Never store a picked file over the host's live file ([d96a2a5](https://github.com/ChristopherVR/ooxml/commit/d96a2a5acf38ed04d0bfe8b334577dcadc771467))
- **ui:** Never store an open visio drawing in the next file ([a8cad4d](https://github.com/ChristopherVR/ooxml/commit/a8cad4d708955b2ed04e2d90ba9fc4450e87bc7b))
- **ui:** Never report a document with unsaved edits as live ([cd09af7](https://github.com/ChristopherVR/ooxml/commit/cd09af7a983c45808d08c8dd7f75f2159610eb76))
- **ui:** Save no excel workbook to a storage that does not hold it ([99703f8](https://github.com/ChristopherVR/ooxml/commit/99703f8757721fb2c4739fe0c135b7d153d71c42))
- **ui:** Save no word document to a storage that does not hold it ([cfb5e0d](https://github.com/ChristopherVR/ooxml/commit/cfb5e0d8a40c3f698b534b53226a0730e62466d1))
- **ui:** Follow no storage set for the next file in word and excel ([6338e53](https://github.com/ChristopherVR/ooxml/commit/6338e5328608b8adbb34e4b429c5a290fc6ebd26))
- **ui:** Combine a restored recovery copy with the newer file ([5b9e3a3](https://github.com/ChristopherVR/ooxml/commit/5b9e3a33618e05285ff45749966c2d3fd6424e9a))
- **pptx:** Forget a pointer that was released outside the page ([894711f](https://github.com/ChristopherVR/ooxml/commit/894711fd966d4fe0cf7d40b10befcfa0ebdd4f93))
- **pptx:** Keep the open deck out of the next live file ([150a829](https://github.com/ChristopherVR/ooxml/commit/150a8291e40bf29a54ba604fd0f534150e012f66))
- **ui:** Take no file for the one of a storage set while it loads ([44608e5](https://github.com/ChristopherVR/ooxml/commit/44608e5f989bcfb936bd7399d2432790de0dccca))

### Performance

- **ui:** Build live changes as an entry of their own ([5dda793](https://github.com/ChristopherVR/ooxml/commit/5dda793e620cab6537030dd9afe16611ebd2b658))
- **ui:** Load visio's file browser words with the first provider ([85db0c0](https://github.com/ChristopherVR/ooxml/commit/85db0c03135221e970e434f50e43f4fda4cf7c13))
- Keep visio's live changes out of the suite's start file ([88506b4](https://github.com/ChristopherVR/ooxml/commit/88506b48c7cc7683293a7176a18e7534f4e0917d))

### Refactor

- **ui:** Find visio's focused element where it is needed ([1ea8312](https://github.com/ChristopherVR/ooxml/commit/1ea83121aefbb034f94f68a755ea87dadc04c1c7))

### Testing

- **ui:** Follow the copy of a live workbook after save as ([6d939cd](https://github.com/ChristopherVR/ooxml/commit/6d939cdab25cb9025faa686aad66def813205e99))
- **docx:** Drop the check of the former ruler placement ([d9361c2](https://github.com/ChristopherVR/ooxml/commit/d9361c2ab458e8bcb86e532b71549fbceae66ca5))
- **ui:** Announce earlier changes to a new follower ([7fd57a1](https://github.com/ChristopherVR/ooxml/commit/7fd57a119d0035cd2c4fcaef3f978b44d79d1fbe))
- **pptx:** Load the live code before the clock is faked ([c30317f](https://github.com/ChristopherVR/ooxml/commit/c30317f37abfe547b427a42e724b8edfe41d9954))
- **ui:** Cover renumbered pages in an open visio drawing ([928bf9c](https://github.com/ChristopherVR/ooxml/commit/928bf9cc9623e3ae16b43dc2e7de2402264d6833))
- **pptx:** Let a save bring the changes of others ([8a366cb](https://github.com/ChristopherVR/ooxml/commit/8a366cb018d8663bb343ff2221c02efb2b250cb8))
- **ui:** Read the live code from source in the pptx projects ([2c86cd9](https://github.com/ChristopherVR/ooxml/commit/2c86cd9e47b8894371af0a35c93457e2cfb2bc9c))
- **pptx:** Load the merge code before a live test holds the clock ([0af8d5c](https://github.com/ChristopherVR/ooxml/commit/0af8d5c0cc7b039fe96d3cfea718ab351cc1fca1))
- **pptx:** Wait for the pictures code in the notes page tests ([90cfad7](https://github.com/ChristopherVR/ooxml/commit/90cfad76284a780ec9fcec78a67fb57cd5fee7ef))

## [3.4.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.4.1) - 2026-12-24

### Bug Fixes

- **docx:** Align ruler with wide landscape sections in Print Layout ([344c561](https://github.com/ChristopherVR/ooxml/commit/344c561f8f713b9c391407ae2a85efbf426a4692))
- **docx:** Read section marginLeftTwips and marginRightTwips in ruler sync ([1417d6c](https://github.com/ChristopherVR/ooxml/commit/1417d6c2a962311d3f5aee157c18273c503e5ed6))

## [3.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.4.0) - 2026-12-24

### Features

- **pptx:** Line up every Format pane row in the cards look ([d015aba](https://github.com/ChristopherVR/ooxml/commit/d015aba4ab3a23d4c1aebcfe63319af0cee2bb96))
- **ui:** Give Word, Excel and Visio the cards look ([b2d9fb7](https://github.com/ChristopherVR/ooxml/commit/b2d9fb7b2af39fcc1b7b171d070d7f2911abd002))
- **ui:** Add one dialog for save conflicts ([783c49e](https://github.com/ChristopherVR/ooxml/commit/783c49e9dbaabcba1d5a1f9d7eeb55f2e293982d))
- **docx:** Resolve save conflicts in the Word editor ([fb0b7ba](https://github.com/ChristopherVR/ooxml/commit/fb0b7ba660242eba43e5f7886c9f2f8180b4a73b))
- **xlsx:** Resolve save conflicts in the Excel editor ([23abca8](https://github.com/ChristopherVR/ooxml/commit/23abca8cb4182701ff314cdd9ecf25527c7edd6e))
- **visio:** Resolve save conflicts in the drawing editor ([b723d15](https://github.com/ChristopherVR/ooxml/commit/b723d1566cd0187dc778f8bd6f40bc1c9761beca))
- **pptx:** Resolve save conflicts in all five bindings ([4da120a](https://github.com/ChristopherVR/ooxml/commit/4da120a554a7acf11810471bd602849d680cfcff))
- **ui:** Translate setting and object names in save conflicts ([73e9f85](https://github.com/ChristopherVR/ooxml/commit/73e9f850dc85309435c4116e8ee40c6f2e1661cf))
- **ui:** Use the final names of Excel places in save conflicts ([ead4621](https://github.com/ChristopherVR/ooxml/commit/ead46216d18b7cb1950fe7f0e78630e4e4d2a900))

### Bug Fixes

- **pptx:** Make the presenter timer count, pause and reset ([9ff3c51](https://github.com/ChristopherVR/ooxml/commit/9ff3c510c49a4c369fa2cfab84808505e0936fe7))
- **pptx:** Keep the notes of read-only decks read-only on phones ([af226f3](https://github.com/ChristopherVR/ooxml/commit/af226f328edf8ad85422346bd8a71d5dbdbf094b))
- **docx:** Offer double-click to edit only where it edits ([145623d](https://github.com/ChristopherVR/ooxml/commit/145623db92328828ce87cf7fd0598f5e3bf6532f))
- **xlsx:** Do not ask for data in a read-only Page Layout ([de2950b](https://github.com/ChristopherVR/ooxml/commit/de2950b659cf1008db74229257e1e97f5360edf1))
- **ui:** Keep quick presses of step buttons from selecting text ([3499206](https://github.com/ChristopherVR/ooxml/commit/3499206d8c1ee4bd43c9cab048a7cd470aa83ba2))
- **pptx:** Hide notes page editing placeholder on read-only decks ([5bb493e](https://github.com/ChristopherVR/ooxml/commit/5bb493e318c2f81f5987590a910a4d2163d47c6c))
- **pptx:** Keep the display language in dialogs outside the viewer ([4641873](https://github.com/ChristopherVR/ooxml/commit/46418734970b16cdca185efcd8f84be1c1b6589d))
- **docx:** Write mail merge blocks in Japanese and Korean order ([318e46f](https://github.com/ChristopherVR/ooxml/commit/318e46f181f53bd1847eb2529071db71b4498431))
- **ui:** Use the published Japanese and Korean terms ([2b635db](https://github.com/ChristopherVR/ooxml/commit/2b635db8d30152b7ae8292560fbeb8362bcd7657))
- **ui:** Clear the save notice directly under a shadow root ([523716b](https://github.com/ChristopherVR/ooxml/commit/523716b28e09dc9014438f74b8311b4383762735))
- **ui:** Keep the save notice when it follows an earlier one ([dbf077a](https://github.com/ChristopherVR/ooxml/commit/dbf077a6078be68a2ce87fd4561f787d3304f662))
- **ui:** Name parts and properties in save conflicts in plain words ([e00e087](https://github.com/ChristopherVR/ooxml/commit/e00e0879bf8a85eddc8dc5f6e6322086640f6fca))

### Performance

- **ui:** Keep the save conflict code out of the shared chunks ([0144989](https://github.com/ChristopherVR/ooxml/commit/0144989e3a2c4613ba9bd43d70c27eb53946ed67))
- **automation:** Load what a save conflict needs with the conflict ([d62ffd3](https://github.com/ChristopherVR/ooxml/commit/d62ffd3bb8815eae66bd8ea27380a5d1b78c6e06))

### Refactor

- **site:** Use the shared save conflict dialog in the suite ([0d8a947](https://github.com/ChristopherVR/ooxml/commit/0d8a947407603021cde8229d95243cdb13cd246d))

### Testing

- **visio:** Read the plain text of the saved shapes ([6d329e9](https://github.com/ChristopherVR/ooxml/commit/6d329e9d0616ba7c4236d7f66cfc0ac8476fbe5c))
- **pptx:** Wait for the save notice, which loads on demand ([1c14240](https://github.com/ChristopherVR/ooxml/commit/1c14240d4d7240b64f1976ec879e2f8881de8093))

## [3.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.3.0) - 2026-12-24

### Features

- **pptx:** Let reused slides take the theme of the deck ([d9b5d0e](https://github.com/ChristopherVR/ooxml/commit/d9b5d0e2e92a3e5e6e66cfaf80ea251b02dd33e4))
- **pptx:** Format the whole selection from the home tab ([13ca067](https://github.com/ChristopherVR/ooxml/commit/13ca0679ec538f14c5c469e2138d41f54beb18c5))
- **pptx:** Change text and zoom in notes page view ([8cb5dda](https://github.com/ChristopherVR/ooxml/commit/8cb5dda36d156f9fa9e3c7075a2842e028f42d8e))
- **pptx:** Switch the text direction of table cells ([b2a21d5](https://github.com/ChristopherVR/ooxml/commit/b2a21d5c9792192a53bb25a8aec2c071f879dcb6))
- **pptx:** Copy, cut and paste the whole selection in every binding ([8c24d87](https://github.com/ChristopherVR/ooxml/commit/8c24d872a88f03a1d020100fd4d34bfc46722373))
- **pptx:** Let the Paste button read what another application copied ([d7d7b7e](https://github.com/ChristopherVR/ooxml/commit/d7d7b7eb661591a7d15050530f1b21a07ed5971a))
- **pptx:** Change a picture to an SVG, compress still GIF, WebP and BMP ([7ca0d1d](https://github.com/ChristopherVR/ooxml/commit/7ca0d1deefe568401726dd593eaa8c3c4452bf28))
- **pptx:** Record audio from the microphone onto a slide ([4df88f9](https://github.com/ChristopherVR/ooxml/commit/4df88f9307420114cf8345b3428981db07c19a04))
- **xlsx:** Print picture shapes, borders, shadows and glow in the pdf ([059d8cd](https://github.com/ChristopherVR/ooxml/commit/059d8cdfeb253a3bf79696e7b4358fed42719235))
- **docx:** Paste copied shapes, text boxes and charts as themselves ([dbf24c5](https://github.com/ChristopherVR/ooxml/commit/dbf24c5a9d059e84cb946cbbcb001d5fcfd54c69))
- **docx:** Format new comments and replies, with undo in the box ([40605c1](https://github.com/ChristopherVR/ooxml/commit/40605c1f635cee5d49a2c119a0c7b63ed0480822))
- **docx:** Crop and right-click pictures on Print Layout pages ([17fa6bb](https://github.com/ChristopherVR/ooxml/commit/17fa6bb0b79e3fe45c77132e0178d34445eb86ba))
- **docx:** Read and set legacy form fields from Word macros ([0c73356](https://github.com/ChristopherVR/ooxml/commit/0c7335684a4ffbfbe48e33f3375609587144c143))
- **docx:** Update USERNAME, USERINITIALS and TEMPLATE fields ([25c97fe](https://github.com/ChristopherVR/ooxml/commit/25c97fe85d2406f811e27bf0415b127adf2812ce))
- **docx:** Give Draw and host ribbon tabs a KeyTip ([09a67de](https://github.com/ChristopherVR/ooxml/commit/09a67dec82899a94e924037b54585e7dbe150eeb))
- **visio:** Format the text typed next at the insertion point ([60f7468](https://github.com/ChristopherVR/ooxml/commit/60f74683a5a69e14d2ce5483d8ed79902f5cd3e1))
- **visio:** Choose the columns when importing an org chart ([f9afec0](https://github.com/ChristopherVR/ooxml/commit/f9afec02bfccb1b9d01b8d6d2293a34729d98fd9))
- **visio:** Open the thesaurus of the host's proofing service ([1223cde](https://github.com/ChristopherVR/ooxml/commit/1223cde58c942c1f5e01735cc3a956803c73163d))
- **visio:** Protect the drawing with Protect Document ([302beda](https://github.com/ChristopherVR/ooxml/commit/302bedab3e4e004fddce163f9a9ef6683caa4c9d))
- **visio:** Compress and balance GIF and TIFF pictures ([9708a37](https://github.com/ChristopherVR/ooxml/commit/9708a37b896923bc4190dd7b88c1150601513890))
- **visio:** Edit help, copyright and data texts in Shape Name ([567a425](https://github.com/ChristopherVR/ooxml/commit/567a42578af12c363eb5159b014efd36dcbfd2f3))
- **ui:** Run UserForms with multi-line text boxes ([aa60bf6](https://github.com/ChristopherVR/ooxml/commit/aa60bf60b0b88c7248da2a075ecb49f0f2784c2a))
- **docx:** Set line spacing, indents and flow options from macros ([3a0aeec](https://github.com/ChristopherVR/ooxml/commit/3a0aeec5da7228ce38e4f8763b78ad6835300640))
- **ui:** Follow MatchEntry in every UserForm list ([f56a4ce](https://github.com/ChristopherVR/ooxml/commit/f56a4cef1c3f641e222b385c53fe300742d96de9))

### Bug Fixes

- **pptx:** Keep format pane character fields to the selected words ([cfaee98](https://github.com/ChristopherVR/ooxml/commit/cfaee9846e4a88afd047e0847985fc0bc6858fe3))
- **pptx:** Use the deck's light colour for diagrams in the Format pane ([7e82737](https://github.com/ChristopherVR/ooxml/commit/7e82737ea95df21481d6f9fc9171d1c97607edda))
- **xlsx:** Keep the proportions of quarter-turned worksheet shapes ([fdac2f0](https://github.com/ChristopherVR/ooxml/commit/fdac2f0c1491df1a5c0ac1fa53ef20a29c116912))
- **docx:** Keep linked pictures through cut, copy and move ([f75ae63](https://github.com/ChristopherVR/ooxml/commit/f75ae63a7867709b50a0fda1b2cbf0247c789141))
- **visio:** Say when formulas keep formatting from changing ([273eeb9](https://github.com/ChristopherVR/ooxml/commit/273eeb94e3f9a7b757b8b60b57fc8a32fffb512d))
- **docx:** Do not paste a drawing into a locked document ([7f2b179](https://github.com/ChristopherVR/ooxml/commit/7f2b1791721d75d06bed51c2b31036bdf81d8b8f))
- **pptx:** Drop the slide links of SmartArt from an exported slide ([b15f0e2](https://github.com/ChristopherVR/ooxml/commit/b15f0e268dd9f22449060a89540d07c0f6715520))
- **vba:** Update the interpreter to 0.2.131 and close forms on Reset ([#1174](https://github.com/ChristopherVR/ooxml/issues/1174)) ([058fc82](https://github.com/ChristopherVR/ooxml/commit/058fc8208b8e460153e92f71ac7c2194f31feade))
- **docx:** Break pages between the rows of a turned merged cell ([5a4ea1d](https://github.com/ChristopherVR/ooxml/commit/5a4ea1d7d91cf7fa3c5c9a13e814cd684e9e76ba))

### Performance

- **pptx:** Load the screen and camera recorders when one is used ([7489f8f](https://github.com/ChristopherVR/ooxml/commit/7489f8fa7335fe7d3a5ac267cdab721b5ca5a9dc))
- **docx:** Load picture, crop, style and paste dialogs on demand ([0867311](https://github.com/ChristopherVR/ooxml/commit/0867311393bc124b35eecd93acb7d19b29103cfc))
- Load the code of rare edits only when they need it ([c632fd0](https://github.com/ChristopherVR/ooxml/commit/c632fd04b115f2a1dea048680a4c396688154344))

### Refactor

- **pptx:** Move two text edit rules from the ui to the core ([0ee4186](https://github.com/ChristopherVR/ooxml/commit/0ee4186c5921e990e9ed203b9d6745039fc2e141))

### Chores

- **ui:** Refresh the custom elements manifest ([1561768](https://github.com/ChristopherVR/ooxml/commit/1561768a6f4afd395d3cbddd835d1eee148ec854))

## [3.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.2.0) - 2026-12-24

### Features

- **pdf:** Embed CID-keyed CFF fonts as the glyphs used ([6344c89](https://github.com/ChristopherVR/ooxml/commit/6344c895b06e8c709408ca58345145ab55503dbe))
- **ui:** Insert OBJ, STL, PLY and 3MF models in the Office editors ([7cbe9f3](https://github.com/ChristopherVR/ooxml/commit/7cbe9f35e52ea2cf89a5bc8ec0cd0c15629a54df))
- **ui:** Keep the spreadsheet usable while it calculates ([002b886](https://github.com/ChristopherVR/ooxml/commit/002b8865ce431654a8cc97cf0e7c8b06b6d99f0e))

### Bug Fixes

- **pptx:** Read the 3D scene of a model in metres ([8ea5761](https://github.com/ChristopherVR/ooxml/commit/8ea576147d694e426180f17f507f29c24f472f53))
- **ui:** Print and filter with final spreadsheet results ([13378cb](https://github.com/ChristopherVR/ooxml/commit/13378cb29714bf6dbcbe9d2723447c54a6c6b08c))

### Testing

- **docx:** Give the bookmark test its own range rectangles ([cb142bb](https://github.com/ChristopherVR/ooxml/commit/cb142bb943085775000f4ad2327eea09d14b2d74))

## [3.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.1.0) - 2026-12-23

### Features

- **pptx:** Render package-backed collaboration media ([ec97dc9](https://github.com/ChristopherVR/ooxml/commit/ec97dc9a344c40f0447f021b9850b098970dcbd2))
- **pptx:** Publish collaboration media after host storage ([4bf45a2](https://github.com/ChristopherVR/ooxml/commit/4bf45a2fcb070c160d78ebd8abf86bf45e964a51))
- **docx:** Turn the text of cells in nested tables ([c81e7f5](https://github.com/ChristopherVR/ooxml/commit/c81e7f526fbdf0d852d375cfeb7dd9acb0665c9a))
- **docx:** Break words between characters with word wrap off ([710b9d6](https://github.com/ChristopherVR/ooxml/commit/710b9d6d1f74b4aed10be793dfc4dfdec438f7e4))
- **docx:** Show altChunk comments and archive pictures by location ([3e0416e](https://github.com/ChristopherVR/ooxml/commit/3e0416e4e3f0a5d34791ff0ddca939d8f93acf50))
- **math:** Edit equations with formatted signs and script letters ([5334b58](https://github.com/ChristopherVR/ooxml/commit/5334b58e5411cad33c57b2cfbbd8e7716607804c))
- **vba:** Give macros MatchEntry and a With form's Initialize ([2fa30eb](https://github.com/ChristopherVR/ooxml/commit/2fa30eb76fb7d56c1440c86a68e3ce713f258963))
- **visio:** Change the type of an org chart position ([5a7b2d2](https://github.com/ChristopherVR/ooxml/commit/5a7b2d28b31b14006c4f2bad3b35aa7b50310d50))
- **diagram:** Turn SmartArt labels the way Office does ([31ea83d](https://github.com/ChristopherVR/ooxml/commit/31ea83daf9fb540fc6c5659b8e8dfe33f84aaa9a))
- **pptx:** Draw SmartArt gallery tiles from the layout itself ([4577bf3](https://github.com/ChristopherVR/ooxml/commit/4577bf3e7b73bf276b305b4edde094ded71c70a9))
- **docx:** Bookmarks of every story in insert, go to and text boxes ([b6c725f](https://github.com/ChristopherVR/ooxml/commit/b6c725f61aefe05715bba5ffb0b7f10bec685ebb))
- **docx:** Share the definition of a list made in a shared document ([414d9f0](https://github.com/ChristopherVR/ooxml/commit/414d9f0f57ae93db8f38bc212eb6cff98b7273c2))
- **docx:** Give a control its state back when an edit is rejected ([2dc111c](https://github.com/ChristopherVR/ooxml/commit/2dc111c98c25adbb7173ffca3e97bef4d18b6b4c))
- **docx:** Find and remove invisible content in inspect document ([e5ab3ab](https://github.com/ChristopherVR/ooxml/commit/e5ab3ab912d845ff9166984df5d8e69d329470e4))
- **docx:** Draw objects and change links in comments ([f8c75eb](https://github.com/ChristopherVR/ooxml/commit/f8c75eb155a2e747cae87488b6a4566e0d93cc1c))
- **xlsx:** Open several windows on one workbook ([96406ae](https://github.com/ChristopherVR/ooxml/commit/96406ae1851e839fb4e60a4887db63a9fb15af46))
- **xlsx:** Show icon rules with the user's own icons and a formula ([6a91cc1](https://github.com/ChristopherVR/ooxml/commit/6a91cc12d4a0f290f1709c516ff03809eed030c9))
- **pptx:** Show mixed values on every format control ([2358ff4](https://github.com/ChristopherVR/ooxml/commit/2358ff49ffc49e1831ab2fea3f532e349030d6e7))
- **pptx:** Keep the edited paragraphs for the Format pane ([2f87c80](https://github.com/ChristopherVR/ooxml/commit/2f87c807a79bedfa0f4b5432a935714dad26df6c))
- **pptx:** Draw equations in the notes editors ([83bbd28](https://github.com/ChristopherVR/ooxml/commit/83bbd286efcc66891f6a953d84cb8cdb3585c0c5))
- **pptx:** Draw a new table as a rectangle ([fa8d12b](https://github.com/ChristopherVR/ooxml/commit/fa8d12b423965ab9c36f40db799edfd261e99ec4))
- **pptx:** Fill table cells with a picture and add Table Background ([4c80d04](https://github.com/ChristopherVR/ooxml/commit/4c80d04978d8f96268da566f28850e03392ed867))
- **docx:** Give a room's lists small numbers in a saved model ([ca13944](https://github.com/ChristopherVR/ooxml/commit/ca13944ffbfd0efd82510d8ef122ba93481e4f1c))
- **docx:** Tell the others of a list that could not be shared ([b5fea2d](https://github.com/ChristopherVR/ooxml/commit/b5fea2d3f689a3665965e3328b9023a0529edeef))
- **docx:** Tell who joins that their changes were replaced ([5d301d6](https://github.com/ChristopherVR/ooxml/commit/5d301d6930f0eb8f7b993a0964e0795daa57d807))
- **ui:** Paste PowerPoint elements between files and windows ([abe71b5](https://github.com/ChristopherVR/ooxml/commit/abe71b5e2866f63aa464659bf027cbdd876b8a3d))
- **docx:** Delete empty comment parts, let personal data be saved ([1d1fcd0](https://github.com/ChristopherVR/ooxml/commit/1d1fcd0652abec4a5001407329421ab3a471e39d))
- **docx:** Fix accessibility findings inside text boxes ([e0da0d6](https://github.com/ChristopherVR/ooxml/commit/e0da0d6a9912923945c6fe5f305dfde4bb94af69))
- **opc:** Sign and verify with ECDSA keys ([25634c7](https://github.com/ChristopherVR/ooxml/commit/25634c7527b6b00b179d7059ebb8cdcde96533d9))
- **docx:** Offer Sign on signature lines in headers and footers ([7d1377a](https://github.com/ChristopherVR/ooxml/commit/7d1377ae1ef0c1050b0dc07df1c5325776a0690b))
- **docx:** Draw linked pictures where the host allows it ([4d11692](https://github.com/ChristopherVR/ooxml/commit/4d11692f5edae39c1e67ce5e703b56bb8b032b89))
- **xlsx:** Edit the formula that turns icon rules on ([1cc18b1](https://github.com/ChristopherVR/ooxml/commit/1cc18b14c851a6a7986e7024e4ff6b17492d1e8c))
- **xlsx:** Turn synchronous scrolling off and reset window positions ([1dcfc1b](https://github.com/ChristopherVR/ooxml/commit/1dcfc1b7202fe3545bcd25f3ee006f1dca9d6bf3))
- **docx:** Give the tabs a user makes a keytip ([e24bb50](https://github.com/ChristopherVR/ooxml/commit/e24bb5048bbb5d82000f9547523ebeb0e3e7e1ca))
- **visio:** Offer .vst templates in the Open dialog ([9339d41](https://github.com/ChristopherVR/ooxml/commit/9339d41f79a657a86f6ea1ba8c4e003c2bf5fb4d))
- **pptx:** Hide a ribbon tab whose commands the host all hides ([e52196a](https://github.com/ChristopherVR/ooxml/commit/e52196a29206010f6a15d23633d26848657fd9fe))
- **visio:** Name and protect shapes from the Developer tab ([b0db64f](https://github.com/ChristopherVR/ooxml/commit/b0db64fed20605a33c33c82cebf6ba2d51171753))
- **visio:** Format the text being edited from the Text dialog ([976125f](https://github.com/ChristopherVR/ooxml/commit/976125f3e4a5d87d9dac8e6330ab28bac0b173eb))
- **visio:** Type over page, group and link cells in the ShapeSheet ([b346c86](https://github.com/ChristopherVR/ooxml/commit/b346c867acf8340dbb5cb6312584bcda6b332d7d))
- **visio:** Save a drawing as PDF/A ([4fc836f](https://github.com/ChristopherVR/ooxml/commit/4fc836fd4d19f2c2be1ab7064b02542b2b8c24a4))
- **pptx:** Merge and split table cells in the object model ([9b3460d](https://github.com/ChristopherVR/ooxml/commit/9b3460d4b7f708bb43cdd185791775ee913cc921))
- **pptx:** Add hyperlinks to the object model and a tool for words ([2345225](https://github.com/ChristopherVR/ooxml/commit/23452258fa6846ec180ed7b5ed5ee0b1b6c4b516))
- **pptx:** Duplicate the whole selection with its connectors ([9006434](https://github.com/ChristopherVR/ooxml/commit/900643474cced711230002f38db5e4acbc8b2871))
- **pptx:** Add theme steps to table background and sample everywhere ([52e92ef](https://github.com/ChristopherVR/ooxml/commit/52e92ef5407e5277f203f0cef69d6122b336e081))
- **pptx:** Draw equations in presenter and printed notes ([f272b80](https://github.com/ChristopherVR/ooxml/commit/f272b807d9cfed66b5ba2a18c5ab6a864ea95450))
- **pptx:** Edit how a picture tiles or stretches in its frame ([beb8492](https://github.com/ChristopherVR/ooxml/commit/beb849281c5e7e77383afa3df1575fd206868ea3))
- **pptx:** Set table paragraph spacing and indents in the pane ([93f4b74](https://github.com/ChristopherVR/ooxml/commit/93f4b74d926490a69153463bb44d2acfbc1864d5))

### Bug Fixes

- **drawingml:** Keep a chart when the EMF converter loads slowly ([327cd48](https://github.com/ChristopherVR/ooxml/commit/327cd4875a5aa55b6c48af6422f8551e0a91820b))
- **pptx:** Keep an edit whose media is still uploading ([7865b53](https://github.com/ChristopherVR/ooxml/commit/7865b53e202dbd70bc3cc2a42549a338e85818e1))
- **pptx:** Keep undo working in a room the viewer opened itself ([f6bfdbb](https://github.com/ChristopherVR/ooxml/commit/f6bfdbba74182b4381ef9f75c18d61476c70d1ac))
- **pptx:** Track slide rail focus again after listeners are removed ([6ec7e0e](https://github.com/ChristopherVR/ooxml/commit/6ec7e0ef9fe5d0d20fb9c56a26fa777c1a70d450))
- **ui:** Check a picture address and a gradient before css paints them ([7396538](https://github.com/ChristopherVR/ooxml/commit/73965388975bc6fef291dc6ae0c2b2bcf27a7b60))
- **ui:** Keep each style value inside its own declaration ([5c248f9](https://github.com/ChristopherVR/ooxml/commit/5c248f9dfaff72ebbdbfde0886d1c734d2c2b697))
- **ui:** Write only numbers into the size and turn of an element ([96575ef](https://github.com/ChristopherVR/ooxml/commit/96575ef2e6e1bef7148dcafee40be4e3869a335f))
- **ui:** Write the pattern swatches like the other drawn fills ([ee9a000](https://github.com/ChristopherVR/ooxml/commit/ee9a000254c8bd72b4c0542d690341da1553e8d7))
- **ui:** Check the colour of a comment avatar and of a swatch ([d5624be](https://github.com/ChristopherVR/ooxml/commit/d5624beeb80c0e9234e25ef2d7dad8903f3afb8d))
- **pptx:** Check each picture address of a diagram ([fd8674d](https://github.com/ChristopherVR/ooxml/commit/fd8674d966ff9d8c5fb3304de867c4d504691338))
- **ui:** Write each drawn fill through cssDrawingUrl ([53db572](https://github.com/ChristopherVR/ooxml/commit/53db572512284a2abfe40603974b5fc4903e951e))
- **ui:** Align a label or a cell only by an alignment that a file has ([89d5b73](https://github.com/ChristopherVR/ooxml/commit/89d5b73f49ed6caafcb85f4559a2e0627a7637f9))
- **ui:** Keep primary button text visible in contrast themes ([ab0fb83](https://github.com/ChristopherVR/ooxml/commit/ab0fb83bda03826503086187d69240d560b18500))
- **docx:** Check the table widths a co-author wrote ([9dfce07](https://github.com/ChristopherVR/ooxml/commit/9dfce0766a45a3e0fc78ae94deacaca8e3894d84))
- **pptx:** Show the layout of a slide a co-author adds or changes ([3add6c0](https://github.com/ChristopherVR/ooxml/commit/3add6c0b0b7638c51ed5a4f01516b9d88c278321))
- **pptx:** Save the notes that are still being typed ([3339a7f](https://github.com/ChristopherVR/ooxml/commit/3339a7f725dad6f179394c576f021a1fcf6ed7e3))
- **xlsx:** Keep the link of PivotTable rules on save ([5b2b7ff](https://github.com/ChristopherVR/ooxml/commit/5b2b7ff25f9a694c3e05b630dee3954c26101a9b))
- **docx:** Check a co-author's shape before it is drawn ([d67ae0d](https://github.com/ChristopherVR/ooxml/commit/d67ae0dd3cd360e95c17651f8ca5f6d7c90ec2ff))
- **docx:** Install a room's lists at once and say when one is not shared ([82f599a](https://github.com/ChristopherVR/ooxml/commit/82f599aafaffa92697752650a07a73367bb7e3ab))
- **docx:** Keep both lists that got one number in a shared document ([200feb2](https://github.com/ChristopherVR/ooxml/commit/200feb2a6c58aaefb3ff6e2d40f8062479119275))
- **docx:** Give the headings of a shared document one list for everybody ([65de857](https://github.com/ChristopherVR/ooxml/commit/65de85714fe576733914a2bece60c509e90c1a1b))
- **visio:** Keep all an org chart position holds when its type changes ([b19608e](https://github.com/ChristopherVR/ooxml/commit/b19608e4221df6f79cb881ed90d08607fac590cb))
- **ui:** Draw marks on a highlight fill visibly in contrast themes ([da7ed76](https://github.com/ChristopherVR/ooxml/commit/da7ed76a638930f8115ad623778058cec6b524dc))
- **diagram:** Measure turned SmartArt labels where they stand ([1e1a4d7](https://github.com/ChristopherVR/ooxml/commit/1e1a4d753a0380a1c032db26c73242eead812526))
- **pptx:** Keep SmartArt labels in place when converting to shapes ([c75777a](https://github.com/ChristopherVR/ooxml/commit/c75777ad02d88362af3cd03dc22e3ff5ab6d4c89))
- **ui:** Turn the labels of 3D SmartArt as the flat drawing does ([be98f1f](https://github.com/ChristopherVR/ooxml/commit/be98f1fd182a15467fa537b388a739d58ef2ad9b))
- **diagram:** Colour SmartArt panels from the diagram and its theme ([3a2eb61](https://github.com/ChristopherVR/ooxml/commit/3a2eb61ee07a540cd81ee1486a23730c56668cb3))
- **docx:** Check a co-author's picture before it is drawn ([9a4d805](https://github.com/ChristopherVR/ooxml/commit/9a4d805523480ef7c2ee23a0ecce51387c22230e))
- **docx:** Read text boxes through one check in every command ([8c8f49a](https://github.com/ChristopherVR/ooxml/commit/8c8f49aa0d63bef733c8a75ecd6fb8f2b95d0be5))
- **docx:** Give a list made in a room an id nobody else draws ([d4042ff](https://github.com/ChristopherVR/ooxml/commit/d4042ff447f07198b56d30e406809da17c14b30f))
- **docx:** Keep the lists of a document opened from a model when sharing ([db18a8f](https://github.com/ChristopherVR/ooxml/commit/db18a8fc79504a7bc6c85c53939a1fe0e5182c6a))
- **docx:** Survive shared values that JSON cannot hold ([43dad4c](https://github.com/ChristopherVR/ooxml/commit/43dad4cf1e448a135d4e5aa6447696eb02895004))
- **docx:** Take joining a room back when any part of it throws ([8263457](https://github.com/ChristopherVR/ooxml/commit/8263457f9fc0166c81bff9ee08d86966a3606a8b))
- **pptx:** Write a Format pane value to the paragraphs it was typed for ([fb3a28b](https://github.com/ChristopherVR/ooxml/commit/fb3a28b6158283d08556eb5bcd8cc62560d0127d))
- **pptx:** Let a mixed choice be made and read out as mixed ([dd0cb07](https://github.com/ChristopherVR/ooxml/commit/dd0cb07a3e868199f8ff8d5fd7887fd590fd5bf8))
- **pptx:** Draw no table from a slip of the pointer ([5877d03](https://github.com/ChristopherVR/ooxml/commit/5877d03458ff7a3b44f431ca8b55f897f504caed))
- **pptx:** Keep an equation pasted into the speaker notes ([c3fff0e](https://github.com/ChristopherVR/ooxml/commit/c3fff0ec5af8df8e88fc7423a2a1b018eb72c064))
- **xlsx:** Move the panes of every window with the edit and its undo ([f938ffc](https://github.com/ChristopherVR/ooxml/commit/f938ffcc79f3edbf6166e0bd9a45ae3d44395a5f))
- **ui:** Keep what is typed when leaving an Excel window ([045df85](https://github.com/ChristopherVR/ooxml/commit/045df85064f8f1a5d775959bc750fab9ae1663ba))
- **ui:** Open an Excel dialog that is still loading once ([eb21785](https://github.com/ChristopherVR/ooxml/commit/eb2178543e998362ea6d216f07b3081513a7d54a))
- **docx:** Give the lists of a room ids that 32 bits hold ([b9e48cd](https://github.com/ChristopherVR/ooxml/commit/b9e48cdb683626de18621bb1f5ba0cc9f1393080))
- **docx:** Save an undefined small list number as no list ([4f7f2e8](https://github.com/ChristopherVR/ooxml/commit/4f7f2e814f9f98cabb43e728ae972415e4d7d941))
- **docx:** Drop the lists a building block left behind, and say so ([bd05806](https://github.com/ChristopherVR/ooxml/commit/bd05806e9c6ce6a84e08f1e5c0854e6464e8dc4b))
- **docx:** Put a document and its lists in a new room at once ([53d3000](https://github.com/ChristopherVR/ooxml/commit/53d3000ca2b26096cf2c1cdb64e7599b01745a36))
- **docx:** Leave nothing behind when joining a room fails ([da1f829](https://github.com/ChristopherVR/ooxml/commit/da1f8290b0b1c07f951a40408c9d5c9960e14b0f))
- **docx:** Count only lists towards the most lists of a room ([4e6bd0e](https://github.com/ChristopherVR/ooxml/commit/4e6bd0eb229c9c3801504cb4d9d336161066b204))
- **docx:** Never delete from a room when starting it fails ([6a178eb](https://github.com/ChristopherVR/ooxml/commit/6a178eb025ad6014da7ac09f985116a427856bbd))
- **docx:** Keep a dragged paragraph in a list only others know ([1393a62](https://github.com/ChristopherVR/ooxml/commit/1393a6275ead8c9de5990e52654d87a19ad06d4c))
- **xlsx:** Save a workbook when a report in it cannot be laid out ([2773546](https://github.com/ChristopherVR/ooxml/commit/27735464bfaf7a6600c237ef56a35178cc1cbc94))
- **xlsx:** Open the last dialog asked for while one loads ([03d776d](https://github.com/ChristopherVR/ooxml/commit/03d776d321d38ca4a6575cc47e3908bb87b8eba8))
- **xlsx:** Save a header to the sheet it was typed on ([1de15a1](https://github.com/ChristopherVR/ooxml/commit/1de15a1a2671b2e035f7b7edf8fb36d325d6187e))
- **pptx:** Read a formula of a web page once in the notes ([2ff7f42](https://github.com/ChristopherVR/ooxml/commit/2ff7f421cf1d176c6e544a58102db07d5a2f6c42))
- **pptx:** Keep a pane value to the paragraphs it was typed for ([8de1df3](https://github.com/ChristopherVR/ooxml/commit/8de1df3c17d8ea2e3bb6647a06377c1e1cc71252))
- **pptx:** Count a field's step buttons as the same pane field ([a5139f9](https://github.com/ChristopherVR/ooxml/commit/a5139f9a5ba32de916ac50c8341c81fde43042e8))
- **docx:** Count a saved document as kept when joining a room ([2086a10](https://github.com/ChristopherVR/ooxml/commit/2086a10c9a68dd6bc67bc136e8777fbe676c159e))
- **docx:** Notice every change that joining a room replaces ([29fb9dd](https://github.com/ChristopherVR/ooxml/commit/29fb9dd93629013e8a772f8a65ccaf0bbafcd60a))
- **xlsx:** Say on every save which PivotTable was left out ([a8b0266](https://github.com/ChristopherVR/ooxml/commit/a8b026664c18d36c1460d787d722061b72bdc879))
- **ui:** Style mixed controls only inside the editor ([9239141](https://github.com/ChristopherVR/ooxml/commit/9239141db8db30c3fc6312c2466dba203734bfec))
- **pptx:** Bound what a paste from another file brings along ([0984097](https://github.com/ChristopherVR/ooxml/commit/098409753e8d8a481adcf4f06ed979a13d0aabce))
- **visio:** Say what Group needs ([2ae3102](https://github.com/ChristopherVR/ooxml/commit/2ae3102b01704f49df0e96c5771f65b480398302))
- **pptx:** Paste no space between a formula and its drawing ([88418d8](https://github.com/ChristopherVR/ooxml/commit/88418d81e16171cf81fe9a2e393029cf39f7be1a))
- **pptx:** Draw a new SmartArt after any layout pick ([e0beef7](https://github.com/ChristopherVR/ooxml/commit/e0beef7a9028b5a890d0c300698e7cfb8e2a216d))
- **ui:** Register the colour and paragraph listeners by themselves ([88141af](https://github.com/ChristopherVR/ooxml/commit/88141afef034d4aa6beaffbdaa06bb5d7a72f858))
- **docx:** Paste a copied equation, with its comment ([97cae10](https://github.com/ChristopherVR/ooxml/commit/97cae105466dbf9e0a23505cb95f660a0bea4b63))
- **pptx:** Turn text inside its shape in SVG and PDF exports ([dacd05a](https://github.com/ChristopherVR/ooxml/commit/dacd05acd3681283aef5caf38f86a4c37c879ce7))
- **pptx:** Hold a shared room's numbers and svg colours to ranges ([884b847](https://github.com/ChristopherVR/ooxml/commit/884b847bebaa4e1e820d1480e620e35715676f5b))
- **pptx:** Keep a deleted picture for undo when the deck is reopened ([43faa33](https://github.com/ChristopherVR/ooxml/commit/43faa3316b9d8bc66f24f653e932acc26a46f124))
- **pptx:** Keep redo on a refused edit and resume a waiting show ([fad1c1c](https://github.com/ChristopherVR/ooxml/commit/fad1c1c6aac5201ac9ccce72c72bc4aa947d5836))
- **pptx:** Keep a duplicate in Slide Master view on its layout or master ([bdf60ff](https://github.com/ChristopherVR/ooxml/commit/bdf60ffaf0ffd1efca83f0d95d310c80ab5beb4a))
- **pptx:** Refuse to clear a setting of a slide that has not loaded ([d40c3e2](https://github.com/ChristopherVR/ooxml/commit/d40c3e2a754227242f5f8c6a95874167de13f2da))

### Performance

- **core:** Keep the paint and address checks out of new workbooks ([aebab7e](https://github.com/ChristopherVR/ooxml/commit/aebab7e1bb05f201507a56528ad8f99e95a296aa))
- **visio:** Load mixed group deletion on demand ([98b6512](https://github.com/ChristopherVR/ooxml/commit/98b6512fe630f7fb91a1368a721761166125a49d))
- **ui:** Keep the SmartArt tile drawing out of the shared gallery ([e894a7d](https://github.com/ChristopherVR/ooxml/commit/e894a7df4d9feb3939c7171c23e857595e2e7dff))
- **ui:** Load Excel's rule, sort and link dialogs when first opened ([5ba2994](https://github.com/ChristopherVR/ooxml/commit/5ba2994925d3c86050163d57182a872a41a11496))
- **ui:** Load the Format Cells dialog when it is first opened ([ff442ac](https://github.com/ChristopherVR/ooxml/commit/ff442acf197f7f7dd0a2b1c37b2d25e94c43746c))
- **xlsx:** Drop 24 texts that nothing shows any more ([a0a2c87](https://github.com/ChristopherVR/ooxml/commit/a0a2c8787b6c82c77f5e1e4dddb70dc3156abfe5))
- **ui:** Keep long notes out of the shipped PowerPoint tables ([87e1a16](https://github.com/ChristopherVR/ooxml/commit/87e1a166fce0d8fad25a43d0040c2df66c1346bf))

### Refactor

- **ui:** Drop unused sheet lookups in page layout view ([cfee863](https://github.com/ChristopherVR/ooxml/commit/cfee86375d955d9623a79371201a087bb14f6051))
- **ui:** Keep the mixed state in the checkbox alone ([a7379de](https://github.com/ChristopherVR/ooxml/commit/a7379de5b85715553a6ea330d6dbaba94cae80d3))

### Testing

- **visio:** Register the viewer in its language attribute test ([d6c121e](https://github.com/ChristopherVR/ooxml/commit/d6c121e7a5a4de12eb173c3fd43b3c34373de646))
- **docx:** Put a silent server in the rooms of the tests ([0037ec1](https://github.com/ChristopherVR/ooxml/commit/0037ec1143f3f4f18f8911c9ff50b6240df35b35))
- **docx:** Correct the setup of three tests that could not pass ([beb7218](https://github.com/ChristopherVR/ooxml/commit/beb7218164fa8309ffd1babfa2b8518e4579bad2))
- **xlsx:** Edit a header in a room while a colleague moves its sheet ([85c6e03](https://github.com/ChristopherVR/ooxml/commit/85c6e03648db2c3e8e9ff5fc6551d3398f93bf24))
- **xlsx:** Let the shell of the left-out report test render ([9f69489](https://github.com/ChristopherVR/ooxml/commit/9f6948961010eb27a699e213b2074c71e5f7382b))
- **ui:** Expect Visio to group a line with free ends ([7779f57](https://github.com/ChristopherVR/ooxml/commit/7779f57ce3cfc7185432a4c84b569eff214fe0d7))
- **pptx:** Compare a pasted diagram by its content ([f3b3db0](https://github.com/ChristopherVR/ooxml/commit/f3b3db0530ea1c75e93bbe1254af7b33f8bc56ea))
- **ui:** Bring the SmartArt picker's tiles into view ([fb98d83](https://github.com/ChristopherVR/ooxml/commit/fb98d834ca4df63f4feade7a23c3adbbc37e8ed1))
- **pptx:** Give the held paragraph tests fresh modules ([4ccc19b](https://github.com/ChristopherVR/ooxml/commit/4ccc19b99f839d618163367e4a2d78d99f619a95))
- **docx:** Look for pictures with an address in the linked picture test ([02aa5d4](https://github.com/ChristopherVR/ooxml/commit/02aa5d42dcd3dede83bf66d1151fb195d8d17adf))

## [3.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@3.0.0) - 2026-12-23

<!-- release-notes: 3.0 -->

OOXML 3.0 is about working on real files with other people: shared documents keep more of everyone's edits, Word combines two reviewed copies, PowerPoint opens long decks for editing while they load, and Word, Excel, PowerPoint and Visio run VBA macros.

`ooxml-core` and `ooxml-ui` move to 3.0.0 because two behaviours that apps could rely on have changed; they are listed first. The other packages keep their own version numbers. The [release post](https://christophervr.github.io/ooxml/releases/3.0/) describes every change since 2.9 with pictures.

### Breaking changes

- `ooxml-ui`, Word viewers, Excel viewers, PowerPoint viewers and Visio viewers: after File > New the first save arrives as Save As, without the identity of the file that was open before. An app that stores the files has to store it as a new file.

### Migration

- All packages: update the OOXML packages you use together. Packages that depend on `ooxml-core` or `ooxml-ui` ask for 3.0 from their next release.
- `ooxml-ui`, Word viewers, Excel viewers, PowerPoint viewers and Visio viewers: everyone in a shared room should use the same version, since older ones cannot combine some of the new edits.

### Commits

#### Features

- **visio:** Drop picture masters and turned or connected masters ([ecf759c](https://github.com/ChristopherVR/ooxml/commit/ecf759c62e652637dfb7ef86d995a0f5d0a2a561))
- **visio:** Show and edit the ShapeSheet from a Developer tab ([5fb7b46](https://github.com/ChristopherVR/ooxml/commit/5fb7b467df41ad340e3a9413478459d6a26fefe5))
- **pptx:** Add Convert to SmartArt to the Home tab ([0250a32](https://github.com/ChristopherVR/ooxml/commit/0250a327b00cfd76079292da26dbac068f7be1c2))
- **pptx:** Add notes page view and edit notes and handout masters ([dfeec0a](https://github.com/ChristopherVR/ooxml/commit/dfeec0a14e4d6d0006ca6faa3123a39893c2f517))
- **pptx:** Add draw table, eraser, table size and table effects ([6e53903](https://github.com/ChristopherVR/ooxml/commit/6e53903773260595f8571edac80993310c02e1db))
- **xlsx:** Freeze the visible rows and columns of a scrolled window ([1e3cbfa](https://github.com/ChristopherVR/ooxml/commit/1e3cbfa30adef1b51568ac613ce330fbc8a9eb27))
- **xlsx:** Carry basic shapes and sheet passwords in ods files ([f05a12f](https://github.com/ChristopherVR/ooxml/commit/f05a12feaea1a8c2070f913b95c25b341e741e6d))
- **ui:** Edit the tile and stretch of picture-filled shapes ([1d391c2](https://github.com/ChristopherVR/ooxml/commit/1d391c224e59f3e03cae97eec420947454d65811))
- **diagram:** Draw bent hierarchy lines in SmartArt previews ([2519aef](https://github.com/ChristopherVR/ooxml/commit/2519aef6b90bf78a4eb70fd9ed615d12c3304dbb))
- **visio:** Keep more effects and OpenType fonts in PDF export ([120acf4](https://github.com/ChristopherVR/ooxml/commit/120acf4e21a4a4fb4a50dda3cdd3d387c69f4840))
- **visio:** Draw soft edges and blurred reflections in PDF export ([685cc57](https://github.com/ChristopherVR/ooxml/commit/685cc57f218cc2b0060acabd76356307a4e88883))
- **pptx:** Show what a save could not keep ([1025968](https://github.com/ChristopherVR/ooxml/commit/102596803b7c8e426ab437be4f2109c9564ee07a))
- **docx:** Inspect collapsed headings and more hidden text ([9b898ab](https://github.com/ChristopherVR/ooxml/commit/9b898ab06b3ff5ccc44c1bee5cabf81875265b3b))
- **docx:** Item comments and gallery control settings ([2372a86](https://github.com/ChristopherVR/ooxml/commit/2372a86d33a3d369a33c9329a6ab9d709f51869b))
- **docx:** Exceptions for people and style choice in protection ([85af452](https://github.com/ChristopherVR/ooxml/commit/85af452898763ab90468a4a11173d92692cb50b9))
- **xlsx:** Apply table criteria and colour sorts in sheet views ([da7c30a](https://github.com/ChristopherVR/ooxml/commit/da7c30a568176568ec82c9ac3a1f1fe71bcea03f))
- **xlsx:** Let the host keep the user's custom lists ([bdaa7fa](https://github.com/ChristopherVR/ooxml/commit/bdaa7faa17b491378f65fd3733ad26d543453442))
- **xlsx:** Print cell icons, sparklines and picture outlines ([42658b7](https://github.com/ChristopherVR/ooxml/commit/42658b71d9d4b1a95f8d3783be10a80daa9b4830))
- **xlsx:** Say why another workbook's macro does not run ([cc32574](https://github.com/ChristopherVR/ooxml/commit/cc32574d5e8dd0b1441878a7ce6e222890b57065))
- **pptx:** Add table line, margin, adjustment and custom xml tools ([99c5365](https://github.com/ChristopherVR/ooxml/commit/99c5365c71e2b2f13f317ba4a00f0e9fa0a5b3e3))
- **docx:** Show altChunk content in place, read only ([af27be1](https://github.com/ChristopherVR/ooxml/commit/af27be1794ab3292cfbfe7f51874444479174e21))
- **docx:** Run form field macros and read more calculations ([e1ccef4](https://github.com/ChristopherVR/ooxml/commit/e1ccef4ccd3520057d8fa1e901ec667b85e787d0))
- **math:** Edit equations with mixed run formatting ([d7f0b97](https://github.com/ChristopherVR/ooxml/commit/d7f0b9796ec0ddfc7a1e5bdb4db850cd8e87f2e4))
- **docx:** Show altChunk content in headers, notes and text boxes ([a319d34](https://github.com/ChristopherVR/ooxml/commit/a319d34e14beede19da55780fd75bc79955bb8f8))
- **docx:** Set the lock on quick style set switching ([252e81a](https://github.com/ChristopherVR/ooxml/commit/252e81a411b878c0d4598397342b3acbef0ab426))
- **xlsx:** Replace macro assignments of other workbooks ([bed2b09](https://github.com/ChristopherVR/ooxml/commit/bed2b09081e6574a5fe6a2987d879a108dbfffe5))
- **xlsx:** Draw linked pictures when the host allows it ([8a82092](https://github.com/ChristopherVR/ooxml/commit/8a8209217725c329790812bd4d15ef07a87e51e2))
- **docx:** Show pictures and tables in comments ([8450636](https://github.com/ChristopherVR/ooxml/commit/84506365150908a51bd397dc6d6398b489eb1838))
- **docx:** Update included text and pictures from host files ([da736c9](https://github.com/ChristopherVR/ooxml/commit/da736c9fa0694536af2c4a9b820ad5f1d1ee6fe4))
- **docx:** Convert notes that hold charts, shapes and floats ([cbb42fb](https://github.com/ChristopherVR/ooxml/commit/cbb42fbdea1b1a9be5d4426ff29a93201d698f24))
- **vba:** Type to a row and call UserForm_Initialize again ([f34108d](https://github.com/ChristopherVR/ooxml/commit/f34108df205d229fbb21caa992d1d06f7801a645))
- **pptx:** Name two save losses in every language ([5b25e43](https://github.com/ChristopherVR/ooxml/commit/5b25e4375e31daf15da049896007935b06de70b9))
- **visio:** Type text, colours and Shape Data into the ShapeSheet window ([34cdd29](https://github.com/ChristopherVR/ooxml/commit/34cdd29f9ae419bf2afda0a076ca5520c763fe83))
- **visio:** Grow a page with connectors for an imported org chart ([83e1ec6](https://github.com/ChristopherVR/ooxml/commit/83e1ec616e2c81ed16d8b3386ddd3fcd52adfe85))
- **visio:** Format the selected part of a text while editing it ([bcbc90c](https://github.com/ChristopherVR/ooxml/commit/bcbc90cbaf639c9411faf1eba3858c4817039d3e))
- **chart:** Find map regions by name in the chart's culture ([2a12109](https://github.com/ChristopherVR/ooxml/commit/2a12109a745379631c2879537f7477c038b722e0))
- **pptx:** Keep the chart series order live in a shared session ([7a1f356](https://github.com/ChristopherVR/ooxml/commit/7a1f356b8d70419d6a310bc70b561413ce2746ad))
- **docx:** Insert building blocks with their pictures and notes ([2b6063f](https://github.com/ChristopherVR/ooxml/commit/2b6063f6b97c60eb50247593134b1d38e3e8b94f))
- **pptx:** Draw effects, columns and picture bullets in the deck svg ([3547975](https://github.com/ChristopherVR/ooxml/commit/3547975a426ff02e4556b9b628b7c32892e46fb4))
- **pptx:** Draw tiled and combined slide backgrounds ([dc8d8e0](https://github.com/ChristopherVR/ooxml/commit/dc8d8e0946e79b777e1fa4b8b618b17b78738eac))
- **pptx:** Print slides with the deck's context and pictures ([acf5138](https://github.com/ChristopherVR/ooxml/commit/acf5138c1e71d10cb456989f2dcf40939e4f1e6b))
- **pptx:** Undo Slide Master edits in every binding ([29a167d](https://github.com/ChristopherVR/ooxml/commit/29a167d83b4c76fbb4fd671da3425c1c39fb6599))
- **docx:** Add table rows while others edit the table too ([f37675c](https://github.com/ChristopherVR/ooxml/commit/f37675cadd65d329edf5d09e936fcf4317377bfd))
- **docx:** Share headers, footers and page setup entry by entry ([3339447](https://github.com/ChristopherVR/ooxml/commit/33394479331ff6d73dbc94bf3b250fb337a15bc9))
- **docx:** Add combine to the review tab ([45f5bdc](https://github.com/ChristopherVR/ooxml/commit/45f5bdc99a029c45e6acbfbadeeefee92f467ee5))
- **docx:** Add the accessibility pane to the review tab ([d3f4bde](https://github.com/ChristopherVR/ooxml/commit/d3f4bde7ca20bd5443ce91a365436339d3f2a375))
- **docx:** Mark a find match inside its comment ([c273eb4](https://github.com/ChristopherVR/ooxml/commit/c273eb4183da57bbf017ed70c3608736c4859f37))
- **docx:** Widen paste to stories, pictures and merged formatting ([b7bb029](https://github.com/ChristopherVR/ooxml/commit/b7bb0299970de9f4fd83a4d5bbee0a0d47b368cf))
- **docx:** Alt text for charts and SmartArt, and mark as decorative ([11d65b6](https://github.com/ChristopherVR/ooxml/commit/11d65b6e75b7c5007fa9efb0c8bdce764d4d3a5b))
- **docx:** Check headers, notes and text boxes for accessibility ([6968465](https://github.com/ChristopherVR/ooxml/commit/69684659756a53ea37fd1ee6dc05d81b44b4ffb5))
- **docx:** Select all matches of a search at once ([00fe408](https://github.com/ChristopherVR/ooxml/commit/00fe4085192830826ec566b521be33f5b508b205))
- **docx:** Mark matches and delete lines in comments with pictures ([618d43d](https://github.com/ChristopherVR/ooxml/commit/618d43dfeaea3fc2d65ed220e820dbdeda721c3b))
- **docx:** Draw and erase table lines across several cells ([2ebd52d](https://github.com/ChristopherVR/ooxml/commit/2ebd52d5bdbc964ad36be7e558cd8218223fbf8d))
- **docx:** Remove picture backgrounds and compress every story ([ca064b3](https://github.com/ChristopherVR/ooxml/commit/ca064b31d422e9eca2b98b2a0b3cee9808478e6f))
- **drawingml:** Edit WordArt gradients, theme colors and handles ([c662b22](https://github.com/ChristopherVR/ooxml/commit/c662b22ae4b91b7abeede73e15a44cbddfe04918))
- **ui:** Add ribbon layout and proofing dialogs ([99665d8](https://github.com/ChristopherVR/ooxml/commit/99665d87c5542c4cfa8e09af16fadac539d62319))
- **docx:** Customize the ribbon, proof, hide ink, share and close ([a8680e5](https://github.com/ChristopherVR/ooxml/commit/a8680e52fa48bdd277f90e046bb76985027c11cb))
- **xlsx:** Customize ribbon tabs and groups ([bfb1cc7](https://github.com/ChristopherVR/ooxml/commit/bfb1cc76a7c3a10e7c8a9e0f27e9e7a712f9896d))
- **visio:** Customize ribbon tabs ([14cd0b7](https://github.com/ChristopherVR/ooxml/commit/14cd0b74486e55d17b7a59f8da1e964c935475a7))
- **pptx:** Customize ribbon tabs, proof and hide ink ([213720c](https://github.com/ChristopherVR/ooxml/commit/213720c8ca9f4c5ae6193ae240466d093905887b))
- **ui:** Open a long deck for editing while the rest parses ([f067804](https://github.com/ChristopherVR/ooxml/commit/f067804ad268a676fa90b755e221f2b2f4fb7236))
- **ui:** Hold saves and undo states for slides that arrive late ([0a1fb17](https://github.com/ChristopherVR/ooxml/commit/0a1fb1795e6c1b355424bd7e23d33544b8dfd8d5))
- **ui:** Name each mixed value of a selection and apply it to all ([f93ec05](https://github.com/ChristopherVR/ooxml/commit/f93ec05fa2e1e74446bcabaa8b6c1ab85a733098))
- **ui:** Replace single ribbon controls and hook into dialogs ([cfa3564](https://github.com/ChristopherVR/ooxml/commit/cfa356473385f7973ff44baf7602e0239b92156f))
- **drawingml:** Give solid WordArt fills a theme colour ([55e39a0](https://github.com/ChristopherVR/ooxml/commit/55e39a0112f4c11851ce446281e4b2c23e44e5c6))
- **docx:** Preview picture looks before they are chosen ([7c1ff18](https://github.com/ChristopherVR/ooxml/commit/7c1ff18144e42666477d3c2e3db58778a7d09c3e))
- **docx:** Format comments and edit comments with links ([1fff2b1](https://github.com/ChristopherVR/ooxml/commit/1fff2b1bea603155522ea6dd8b39538f9520e628))
- **pptx:** Move and add objects in Notes Page view ([6519316](https://github.com/ChristopherVR/ooxml/commit/65193167e0a381eef707f354714f8f38e55faa9e))
- **pptx:** Add gradient variations to Table Design > Shading ([9bb8314](https://github.com/ChristopherVR/ooxml/commit/9bb8314ea9f695360daaa26173e9bcb55e53ed97))
- **pptx:** Keep bold and coloured words in Convert to SmartArt ([13950db](https://github.com/ChristopherVR/ooxml/commit/13950dba2024942a7fcc701f83b1ad75247222f7))
- **pptx:** Take GIF, WebP and BMP files in Change Picture ([10566b8](https://github.com/ChristopherVR/ooxml/commit/10566b81a283030b616ae15aa9221ec7b3019f59))
- **docx:** Move bookmarks in headers and notes with their text ([d1ee97e](https://github.com/ChristopherVR/ooxml/commit/d1ee97e7b6b7a5066e3403fd5caa6da352f8f430))
- **pptx:** Say why a blocked linked picture is empty ([d9ad40b](https://github.com/ChristopherVR/ooxml/commit/d9ad40becc08ad0c7747de60d1330bec5307d5ad))
- **xlsx:** Draw the outline and shadow of linked pictures ([86a42f0](https://github.com/ChristopherVR/ooxml/commit/86a42f0101ef7e89989c9a08e64586db8c3d3b4d))
- **docx:** Order mixed-direction text by the full Unicode rules ([dbf82e8](https://github.com/ChristopherVR/ooxml/commit/dbf82e8b4f73a6bb773d79cdac93e8ccb182fc57))
- **pptx:** Carry on a paragraph's format when Enter starts a new one ([e708e3a](https://github.com/ChristopherVR/ooxml/commit/e708e3a2f08f80fb53e58fb4608137c6a42e7ced))
- **pptx:** Leave fields blank where a selection disagrees ([95e9fcf](https://github.com/ChristopherVR/ooxml/commit/95e9fcfde779b81229040508c3207b20b347de47))
- **pptx:** Follow the caret with the paragraph controls ([04f0da9](https://github.com/ChristopherVR/ooxml/commit/04f0da91e35a3dd6e9c2484208c609b7a45865b6))
- **pptx:** Open file > new in its own tab in the office app ([62354f8](https://github.com/ChristopherVR/ooxml/commit/62354f835069514a120037ed65b8192637569b55))
- **pptx:** Edit a long presentation in the office app while it loads ([a50dd3f](https://github.com/ChristopherVR/ooxml/commit/a50dd3fe185012eff366f171a4be1416e59d5a58))
- **ui:** Add japanese and korean to the shared dialogs and fonts ([52d36d1](https://github.com/ChristopherVR/ooxml/commit/52d36d1f79d52a42b08a7a33162afb1ba99f924e))
- **xlsx:** Add japanese and korean ([d1d2f89](https://github.com/ChristopherVR/ooxml/commit/d1d2f89299bccc8fb3b88b9645ab133ec205b8e4))
- **docx:** Add japanese and korean ([a5e2876](https://github.com/ChristopherVR/ooxml/commit/a5e2876266610a8a20f654ba4c4d6214e62bc327))
- **visio:** Add japanese and korean ([eef7265](https://github.com/ChristopherVR/ooxml/commit/eef7265bfa80435dda17e4183283730de297530c))
- **teams:** Add japanese and korean ([89a0396](https://github.com/ChristopherVR/ooxml/commit/89a03964bd76b2c817385e0750985941dc9d0492))
- Give new files and new slides an identity of their own ([6bd78f2](https://github.com/ChristopherVR/ooxml/commit/6bd78f2904ba49a3900fb3b4dd7b40696e22cba0))

#### Bug Fixes

- **visio:** Keep what is typed in the ShapeSheet when others edit ([f4e4438](https://github.com/ChristopherVR/ooxml/commit/f4e44383318c31cb0511db922f400a5ba435488d))
- **visio:** Say plainly when code fails to load and fetch it again ([31e0cc3](https://github.com/ChristopherVR/ooxml/commit/31e0cc30e1737e71e690e8bed2e2163557fb6a33))
- **visio:** Close the ShapeSheet when another shape takes the id ([eaabe59](https://github.com/ChristopherVR/ooxml/commit/eaabe590d9d937257ed590170ca9ae5fbf26d459))
- **visio:** Leave fetching failed code again to the browser ([0f7422b](https://github.com/ChristopherVR/ooxml/commit/0f7422b6f3f759e7e29347e7c110638de5d60770))
- **pptx:** Keep every person's edits in a shared presentation ([3f5c89e](https://github.com/ChristopherVR/ooxml/commit/3f5c89ef1b0e27b1261df79c54b0ee61ddb814f9))
- **pptx:** Merge groups, long text and tables in shared presentations ([d5c329f](https://github.com/ChristopherVR/ooxml/commit/d5c329f81242f02d3c754402b389221b710fce1e))
- **pptx:** Give back the original slides after a gallery preview ([ea7306e](https://github.com/ChristopherVR/ooxml/commit/ea7306edc507dca2cecf0172847ac0ea86c701b1))
- **pptx:** Keep collaborators' edits made between two moves on undo ([a813a1b](https://github.com/ChristopherVR/ooxml/commit/a813a1b437fb5f6a2125df74a63ea67c87e374bf))
- **pptx:** Hold formats back during a composition in list text ([3bfcc4a](https://github.com/ChristopherVR/ooxml/commit/3bfcc4ad2707dc0c41e62586103201e603d27d94))
- **pptx:** Format only the paragraphs being edited ([a0d2f4d](https://github.com/ChristopherVR/ooxml/commit/a0d2f4da1198acd826b1b0cd235bd841ab2354c9))
- **pptx:** Keep shared cells with their column when columns change ([e47024b](https://github.com/ChristopherVR/ooxml/commit/e47024bd54871e60e320b52ebe5e5b16367acaf4))
- **pptx:** Keep shared edits out of Design gallery previews ([d9fc017](https://github.com/ChristopherVR/ooxml/commit/d9fc01706b46bfe51879856e405997d55130b602))
- **ui:** Keep what text converted to SmartArt is tied to ([a5d4e1f](https://github.com/ChristopherVR/ooxml/commit/a5d4e1f6efb98157154384165f52196742fd4e3d))
- **pptx:** Write notes page edits to the slide they were typed on ([be11636](https://github.com/ChristopherVR/ooxml/commit/be116369d3be78b33ef4245de626f79dc32df608))
- **pptx:** Keep notes formatting through an edit ([70b03a7](https://github.com/ChristopherVR/ooxml/commit/70b03a7b4092af4aba06d9dbef685e47d3a958d1))
- **ui:** Keep Notes Page keys and last words on the page ([29c12d5](https://github.com/ChristopherVR/ooxml/commit/29c12d572805f1bbccae4d675f16251cff79bd1b))
- **ui:** Say what Convert to SmartArt cannot keep ([e3bc878](https://github.com/ChristopherVR/ooxml/commit/e3bc878d7860adf73e768049a23eb7478c5cb260))
- **pptx:** Name notes editor runs with secure random numbers ([dbcca4d](https://github.com/ChristopherVR/ooxml/commit/dbcca4d27e7da1340f63d976197fb705b6a93303))
- **docx:** End an editable range where the file ends it ([368f147](https://github.com/ChristopherVR/ooxml/commit/368f14707a64e40dc7351d54224c05c09784c07c))
- **docx:** Give two copies of a moved paragraph ids of their own ([73e4772](https://github.com/ChristopherVR/ooxml/commit/73e4772d78105d06174e7f18625c106f00ffa1b3))
- **docx:** Save editable ranges as the editor showed them ([68369a5](https://github.com/ChristopherVR/ooxml/commit/68369a584a20f8cdee7ef923bbfea4bc88b11ea7))
- **docx:** Save a viewer's copy with duplicate paragraph ids ([d70e09e](https://github.com/ChristopherVR/ooxml/commit/d70e09e4055e70686835232ab3a1ce7d69eb3780))
- **visio:** Say what helps when code keeps failing to load ([a6fbd7d](https://github.com/ChristopherVR/ooxml/commit/a6fbd7d73a81a37f64ff16c01a475eb4427351cd))
- **ui:** Keep the insets with the text of a flipped shape ([52368b8](https://github.com/ChristopherVR/ooxml/commit/52368b8730e0b50bbbe386d9018c46d595f87222))
- **docx:** Keep marks and selectors inside a phonetic guide ([fbd95bf](https://github.com/ChristopherVR/ooxml/commit/fbd95bf4c9acce7f67240d7aa11d7830de356455))
- **docx:** Check what a peer puts in notes, comments and objects ([3cfb34c](https://github.com/ChristopherVR/ooxml/commit/3cfb34caf2c697cc0afdb563eeb83650033547a6))
- **docx:** Keep answered comments and other headers on undo ([b538e1d](https://github.com/ChristopherVR/ooxml/commit/b538e1d3bc7f8c719a75277217e867278f6edbae))
- **docx:** Keep what each person did last in a step session ([cbc308b](https://github.com/ChristopherVR/ooxml/commit/cbc308b6916a5efd95fd1ed0c62d2fc432493ba7))
- **pptx:** Keep newer notes when leaving the notes pane ([5bf5412](https://github.com/ChristopherVR/ooxml/commit/5bf5412ee3d8087d98fb815aea80105e46a0c705))
- **pptx:** Keep effects whose trigger shape was deleted ([1ce671b](https://github.com/ChristopherVR/ooxml/commit/1ce671bfb964451e4221bb1aa5b289df3f82d8b7))
- **pptx:** Play only effects on what is on the slide ([8842a31](https://github.com/ChristopherVR/ooxml/commit/8842a31a7cbff3a353e3eb24607d222bb609804a))
- **pptx:** Do not open the SmartArt picker after the deck closed ([74e69d6](https://github.com/ChristopherVR/ooxml/commit/74e69d6e6597ca707cc3de5268da2894c8d97712))
- **pptx:** Turn Undo off in master views of a shared session ([3e25f2c](https://github.com/ChristopherVR/ooxml/commit/3e25f2cc8dd0604d4f73d1b82ad359886bb15c8f))
- **pptx:** Keep the shared table when an edit has no sure place ([07215ad](https://github.com/ChristopherVR/ooxml/commit/07215adc864de2d2bd95077e88f2d71fa3e142ae))
- **pptx:** Mirror table style outlines in right-to-left tables ([d023dbf](https://github.com/ChristopherVR/ooxml/commit/d023dbf4ebbaac28914a2c5996d02529adb9a68c))
- **docx:** Draw nested table previews from co-authors as text only ([12d96c2](https://github.com/ChristopherVR/ooxml/commit/12d96c2c82b7fe6913e6b6360ed747c59bafbc3d))
- **xlsx:** Freeze from the sheet edge past hidden rows ([ab55028](https://github.com/ChristopherVR/ooxml/commit/ab550284ebdeb8c33d12f192b5621107bf685794))
- **pptx:** Commit typed notes to the slide they were typed on ([daec78d](https://github.com/ChristopherVR/ooxml/commit/daec78dbd9765501ef78c226e24a7e4c2e15ec9b))
- **xlsx:** Finish the frozen pane and calculated item limits ([4ab3b5d](https://github.com/ChristopherVR/ooxml/commit/4ab3b5dee45d91b1b5bdff5e063ffcf0d7263202))
- **visio:** Name the real reason a PDF leaves a font out ([ce63835](https://github.com/ChristopherVR/ooxml/commit/ce63835957845f045485ad4fa163e39a7eba156e))
- **visio:** Write gradients in PDFs with the caller's colours and opacity ([eb83104](https://github.com/ChristopherVR/ooxml/commit/eb83104fb56c623c59b0d0c6586eee31f8716467))
- **pptx:** Keep notes typed while a save renames a new slide ([6ac87c3](https://github.com/ChristopherVR/ooxml/commit/6ac87c3c2ed10609db5bafd9ed6dacbf019bc0fa))
- **docx:** Keep a comment and bookmark on one of two moved copies ([4ec9c0f](https://github.com/ChristopherVR/ooxml/commit/4ec9c0f513d790084d7d73930d959b7e0083679d))
- **docx:** Say that an added or deleted item is not tracked ([4ed162a](https://github.com/ChristopherVR/ooxml/commit/4ed162a8c4692ff05316e9d5506ef0d43a4ec308))
- **docx:** Keep removed exceptions closed and undo within protection ([55c214a](https://github.com/ChristopherVR/ooxml/commit/55c214ad648c040f2dbe8157292616a663412d53))
- **docx:** Keep fields that reach outside a document out of pastes ([bd5a618](https://github.com/ChristopherVR/ooxml/commit/bd5a6180072a3f6a61f4df1f85cfd8b3c9395c83))
- **xlsx:** Bound custom lists and report unprinted sparklines ([0454141](https://github.com/ChristopherVR/ooxml/commit/0454141418bad6227421d4140e66a1ec09b1a062))
- **docx:** Close the review findings on imported content and forms ([4185603](https://github.com/ChristopherVR/ooxml/commit/418560364b4426eaa4e203d583ba40f824414820))
- **docx:** Draw shared field, picture and border values as text ([67b3317](https://github.com/ChristopherVR/ooxml/commit/67b331722b258ab5e1b15f07cf8317243d194c16))
- **docx:** Keep a widened exception through undo in protection ([e2b4ffa](https://github.com/ChristopherVR/ooxml/commit/e2b4ffa424623afc115102bf85ce45a22ed22bd3))
- **xlsx:** Hand back custom lists the editor does not offer ([ef48f12](https://github.com/ChristopherVR/ooxml/commit/ef48f121b9062563b99ec54382c8dacdac405dd1))
- **pptx:** Name table edges the same way in every border command ([cd239e5](https://github.com/ChristopherVR/ooxml/commit/cd239e5588a94e8311bf7f1569d6815fb434ea8e))
- **pptx:** Show a repeated save loss when it is in another place ([92d47c4](https://github.com/ChristopherVR/ooxml/commit/92d47c41ed6346e9791bd2371980a4247e58f500))
- **docx:** Bound included files and keep the host paragraph ([bcd97c5](https://github.com/ChristopherVR/ooxml/commit/bcd97c5bb903aae619f9e0c8ae7a40486180dd5b))
- **pptx:** Show a save loss again when it comes back ([363b375](https://github.com/ChristopherVR/ooxml/commit/363b375a6f2eb9f62876bbc467740e7c260fe295))
- **docx:** Charge included content by what it holds ([fe4aaf7](https://github.com/ChristopherVR/ooxml/commit/fe4aaf7f11b55ec1055fbe8be07b85829c6c5c9f))
- **docx:** Keep picture paragraphs of comments through stale edits ([63d1543](https://github.com/ChristopherVR/ooxml/commit/63d15431f6a9aad671b3deca6bc7b9cfa7051b7b))
- **docx:** Save comment markup only as the own document had it ([01d6a78](https://github.com/ChristopherVR/ooxml/commit/01d6a780777906b2d20cc1b11652de89b5bff790))
- **docx:** Save drawing markup only as the own document had it ([2a76165](https://github.com/ChristopherVR/ooxml/commit/2a7616587260d40057fb2c929e914a004f348274))
- **xlsx:** Refuse linked picture addresses with a password ([f6bb4a9](https://github.com/ChristopherVR/ooxml/commit/f6bb4a98b2570403886dce687be5fc26e59e0ced))
- **xlsx:** Refresh the other pivots when one cannot be refreshed ([95047fd](https://github.com/ChristopherVR/ooxml/commit/95047fdfdad002d90e5dbf9b5db6de8d33bbb32e))
- **pptx:** Keep the selected chart series by its index ([8aa56d0](https://github.com/ChristopherVR/ooxml/commit/8aa56d09a9435269f7c100fe8f582813095c1354))
- **pptx:** Edit the chart series on screen after a save moves it ([3ebc690](https://github.com/ChristopherVR/ooxml/commit/3ebc690ea1d2c4f5d08fcd29616160bebea3ae2b))
- **chart:** List every map row that has no place on the map ([bd35792](https://github.com/ChristopherVR/ooxml/commit/bd35792fc911217e99747e36c9f0743b6517b23b))
- **pptx:** Edit and hide the chart series a row shows ([b23eafb](https://github.com/ChristopherVR/ooxml/commit/b23eafbe0317b506bca2fd91c8b5c7407a619012))
- **visio:** Store typed text and its format as one undo step ([ebb6682](https://github.com/ChristopherVR/ooxml/commit/ebb668244c504547b7f4cf5b836814cdc1c3897b))
- **docx:** Make copies of building blocks independent ([1332ca6](https://github.com/ChristopherVR/ooxml/commit/1332ca62ee7ae517723b72c0b8daebde56e4f358))
- **docx:** Save the list of a building block with it ([e585e47](https://github.com/ChristopherVR/ooxml/commit/e585e47357ee32ef0f10294366f73a806c2e710d))
- **docx:** Match only like nodes when a building block loses a field ([ac9d480](https://github.com/ChristopherVR/ooxml/commit/ac9d480505581a4d7f1a517d07cffc6f04e4f59c))
- **xlsx:** Keep unshared pivots as they are while sharing ([8e5b0e1](https://github.com/ChristopherVR/ooxml/commit/8e5b0e1f354631243dc3fd6a22439006d62de1a9))
- **docx:** Check the equations of a shared document before saving ([aff9742](https://github.com/ChristopherVR/ooxml/commit/aff97428e69e4684737147db133b177bf132c0d9))
- **docx:** Try the chart Format pane again after a failed load ([98b3ebc](https://github.com/ChristopherVR/ooxml/commit/98b3ebcee02d18122a6d0753e4a61ab27a8847f3))
- **pptx:** Keep the shadow of clipped shapes with line effects ([7093c67](https://github.com/ChristopherVR/ooxml/commit/7093c677ffda523afade0cc96f41a3e8306d6a83))
- **pptx:** Print each slide in full, once and in the click ([2d1c2c7](https://github.com/ChristopherVR/ooxml/commit/2d1c2c74e88243dc219e7fad1a0cde5d44eb3eb6))
- **pptx:** Keep every page of a print and restore the slide once ([b1a5ce9](https://github.com/ChristopherVR/ooxml/commit/b1a5ce9e629b098262b1374555ad3ef9e5d51e67))
- **pptx:** Keep collaborators' changes while a theme part loads ([cb8027f](https://github.com/ChristopherVR/ooxml/commit/cb8027fc48553832ff28be530edf5e7d2f4d53f3))
- **pptx:** Keep the id of a new slide over every save ([5fc0267](https://github.com/ChristopherVR/ooxml/commit/5fc0267b55ee29a2e293f37a9805dc2692e146ba))
- **pptx:** Count a save warning as told only when it is shown ([d51021d](https://github.com/ChristopherVR/ooxml/commit/d51021de58a6b06d30aa9e9cd059340c5b362a29))
- **pptx:** Keep slide parts and warnings over master commands ([ceb55cb](https://github.com/ChristopherVR/ooxml/commit/ceb55cb0868ada47b1b0b8cf1236cd92c086fe2e))
- **pptx:** Give the editor's slide what a save sets on its copy ([6594ca0](https://github.com/ChristopherVR/ooxml/commit/6594ca0ba1bfb289fbf8a90589913ccd0d410ccf))
- **pptx:** Continue with the slides that a layout command returns ([7dd0c09](https://github.com/ChristopherVR/ooxml/commit/7dd0c09439d2d996dcf8d0b311096048a59cd929))
- **docx:** Share the text of a header once for every section ([80eb437](https://github.com/ChristopherVR/ooxml/commit/80eb437bd222a25586d8378e98d715874da5ff58))
- **docx:** Check the body a co-author's editor sends ([fe84646](https://github.com/ChristopherVR/ooxml/commit/fe84646e71431e90d18186fe17a3aacf2c86bd9d))
- **docx:** Keep long texts and deep controls of a shared document ([213ef7b](https://github.com/ChristopherVR/ooxml/commit/213ef7b98e67a8dc18af2d813494afd8c3858b9a))
- **docx:** Keep symbol formatting out of text-only pastes ([4026595](https://github.com/ChristopherVR/ooxml/commit/4026595c4fc095e1401cf318935c0bdf8f3a1c60))
- **docx:** Check comment content before the pane draws it ([d7289e5](https://github.com/ChristopherVR/ooxml/commit/d7289e586f0b1a7841309fe416b1edf805cbea3f))
- **docx:** Format every selected match and every cell of a column ([d79d47b](https://github.com/ChristopherVR/ooxml/commit/d79d47bf5bac4f70c97713e846ca7d63a497e5ba))
- **docx:** Keep a nested table in one part of a split cell ([1086a65](https://github.com/ChristopherVR/ooxml/commit/1086a6554c9d620731d48c8c3f9e8fbe42cd4e20))
- **xlsx:** Keep drawings in place on a protected sheet ([55d46e8](https://github.com/ChristopherVR/ooxml/commit/55d46e8446401eb31aaa0d264f3e5cc1c2386ff0))
- **docx:** Keep the original of a picture Word edited ([aed7c3e](https://github.com/ChristopherVR/ooxml/commit/aed7c3e772446ccb206f6565ba4dd1ee6c6639db))
- **docx:** Track text box edits inside the box ([1dac7f2](https://github.com/ChristopherVR/ooxml/commit/1dac7f2812ead37b7ab2ceca443698d9a367fb57))
- **docx:** Ask before opening over unsaved changes ([8f0370e](https://github.com/ChristopherVR/ooxml/commit/8f0370ec16b7fac1f5ea999e2e37abf93a2c5f9b))
- **ui:** Give select lists and submenus the cards look ([b74f9c5](https://github.com/ChristopherVR/ooxml/commit/b74f9c5092e34d02ee616172d562de328675918c))
- **pptx:** Keep hidden ink in exports and prints ([2eb7923](https://github.com/ChristopherVR/ooxml/commit/2eb7923fabb9eb3ec1fc7318b7fc8ced33a691af))
- **docx:** Print the ink that hide ink hides ([62a63e9](https://github.com/ChristopherVR/ooxml/commit/62a63e937ba79f54ec41aa8748b6185a993f0fd0))
- **ui:** Follow a co-author's edits in the spelling check ([a854e7c](https://github.com/ChristopherVR/ooxml/commit/a854e7c3b2f86f61181b15e1eda9427731011074))
- **ui:** Ask before replacing a document that is being saved ([e953307](https://github.com/ChristopherVR/ooxml/commit/e953307a51a7cfaf48509e41fd28ddcc0028770b))
- **ui:** Keep one ribbon tab the host has not hidden ([6332d06](https://github.com/ChristopherVR/ooxml/commit/6332d0652ac42bbfbcf0ce5171ac7907fe106656))
- **ui:** Check the keys of a ribbon layout ([a9fea1b](https://github.com/ChristopherVR/ooxml/commit/a9fea1b4fa79b4726151bcbc9b9235e2c450303c))
- **pptx:** Show hidden ink until an Angular capture ends ([c1c2217](https://github.com/ChristopherVR/ooxml/commit/c1c2217ce8ee4dee9fb0133f4c73f53fa9744faa))
- **ui:** Save a new document while an old save never ends ([3bd029c](https://github.com/ChristopherVR/ooxml/commit/3bd029c4122c3e77080d07a942fb3fce914a9f7c))
- **docx:** Translate the name of an unnamed custom tab ([e0f7cd9](https://github.com/ChristopherVR/ooxml/commit/e0f7cd920f26675b51dffc18e965722c4d91d00b))
- **ui:** Keep a ribbon tab when the host empties the last one ([340c05b](https://github.com/ChristopherVR/ooxml/commit/340c05b08768f2afe59bf0faa723a4f85c62db63))
- **pptx:** Keep theme colours between text boxes and tables ([a8dcf7e](https://github.com/ChristopherVR/ooxml/commit/a8dcf7e50279d94e9e9460be699e92073ec01a10))
- **ui:** Follow held and failed state in replaced ribbon controls ([1e803ae](https://github.com/ChristopherVR/ooxml/commit/1e803aef2cb6c9af01a49f5bbe056038554fc656))
- **ui:** Keep an edited deck when the rest of it fails to load ([f22095f](https://github.com/ChristopherVR/ooxml/commit/f22095f271aa10535797471cd592ffe82911a639))
- **pptx:** Write no json of a deck that has not finished loading ([96c4955](https://github.com/ChristopherVR/ooxml/commit/96c49551dbe730d381d721e4a333b61dc3da2c07))
- **pptx:** Offer a recovery copy again when its load fails ([6a71452](https://github.com/ChristopherVR/ooxml/commit/6a714521ca5a3b51f22986cf586e1cff73e44dc0))
- **pptx:** Let new leave a deck that is not whole ([3ed810c](https://github.com/ChristopherVR/ooxml/commit/3ed810c3d4b1af91aa58f252f74ca038ef6b71e9))
- **docx:** Open a text box on the page drawn after a story closes ([b4b1151](https://github.com/ChristopherVR/ooxml/commit/b4b11517463be41059b3ec5bdd55dc8bf8c47080))
- **xlsx:** Open Text Fill on the workbook theme's gradient colour ([f64cd68](https://github.com/ChristopherVR/ooxml/commit/f64cd6854804e19e441aaeb8ed81c63507af3c11))
- **docx:** Keep the selection when a change of case is tracked ([a5579e5](https://github.com/ChristopherVR/ooxml/commit/a5579e5539c1ba4dc3e3390d5d4956e4d45a124d))
- **docx:** Reach every selected range with links, painter, exceptions ([e90b9c2](https://github.com/ChristopherVR/ooxml/commit/e90b9c25575e348b8ca11ff5520f94d45aa49dcf))
- **docx:** Hold mixed control edits to forms protection and locks ([28c48d5](https://github.com/ChristopherVR/ooxml/commit/28c48d596efaff7bd2956346473767f40a61dc48))
- **pptx:** Ask before new or open drops unsaved changes ([a3cade6](https://github.com/ChristopherVR/ooxml/commit/a3cade61f46222d90de30e64c9901b27f8f7a77b))
- **docx:** Say when a content control cannot be inserted ([8121a6a](https://github.com/ChristopherVR/ooxml/commit/8121a6ab31297196e71947dac503e3bc5db5ef6f))
- **docx:** Keep one save while a document joins a session ([9e74f98](https://github.com/ChristopherVR/ooxml/commit/9e74f989103a45fa35ad2e09d16214ca9a92828e))
- **ui:** Ask about edits made while a file is being chosen ([b9c4a74](https://github.com/ChristopherVR/ooxml/commit/b9c4a74b678d5d367d6b0255f4ab7432b8fd4636))
- **visio:** Ask before replacing unsaved changes ([94a49b6](https://github.com/ChristopherVR/ooxml/commit/94a49b66f1fc9258ca29d0f45fd466234b429fc7))
- **visio:** Ask about edits made while a file is being chosen ([522ba2f](https://github.com/ChristopherVR/ooxml/commit/522ba2fdcd9fe52d2d34e3e5872063303f7eda76))
- **ui:** Name the type of the WordArt colour grid ([fcee594](https://github.com/ChristopherVR/ooxml/commit/fcee594d3dd6a7266e9d688c482b8ece309e85ab))
- **docx:** Check every kept markup of a shared document before saving ([ecdac23](https://github.com/ChristopherVR/ooxml/commit/ecdac23796601f188a33cfd5a9ba8d8d5f01ff00))
- **docx:** Save a shared document without a drawing that fails ([a15bdf4](https://github.com/ChristopherVR/ooxml/commit/a15bdf436e1aef4bb55b2f286caa027992485351))
- **visio:** Count a downloaded copy as saved ([28ca6f9](https://github.com/ChristopherVR/ooxml/commit/28ca6f916745b319039b71513bcc881329f21d9a))
- **pptx:** Keep an equation when speaker notes are edited ([7bf5bcc](https://github.com/ChristopherVR/ooxml/commit/7bf5bcc0f42e8810d8858328140690c3ea837a36))
- **pptx:** Keep gradients, equations and replaced pictures right ([89e28ef](https://github.com/ChristopherVR/ooxml/commit/89e28ef66876815a6a8cd9aaa7ef37905096b423))
- **pptx:** Find the objects of a notes page again after any save ([cc74fc2](https://github.com/ChristopherVR/ooxml/commit/cc74fc2df53b17e6719820a45c6dd489d52b56c4))
- **docx:** Keep the paragraphs of WordArt edited in the dialog ([b3efcec](https://github.com/ChristopherVR/ooxml/commit/b3efcecb355999c6df9fd9211781313549f188da))
- **docx:** Say that live preview is switched for the session ([8128d8a](https://github.com/ChristopherVR/ooxml/commit/8128d8a1885dadda973798e04faf2ee7978a583d))
- **docx:** Show picture previews on the print layout pages ([3c7247a](https://github.com/ChristopherVR/ooxml/commit/3c7247a3e9ec71447c589d38deac58afe6998b45))
- **pptx:** Replace the picture of a loaded picture-filled shape ([d860033](https://github.com/ChristopherVR/ooxml/commit/d860033caaa0a58aaab26ff2a47391c0589bb903))
- **pptx:** Even out the side pane of the cards look ([a885069](https://github.com/ChristopherVR/ooxml/commit/a885069b0a11f07ac6dd8ef811a3406307ecfb4a))
- **docx:** Keep each WordArt line its look and clear a failed preview ([6a1a80f](https://github.com/ChristopherVR/ooxml/commit/6a1a80f8f1f30d4d7fe533e5ed55e7b01d37ec1e))
- **pptx:** Merge changes made at one moment in shared decks ([246d367](https://github.com/ChristopherVR/ooxml/commit/246d3671e3a3e2fd37bece1cb98232d9afe10544))
- **pptx:** Merge notes a collaborator types into an open edit ([c3856c1](https://github.com/ChristopherVR/ooxml/commit/c3856c19b1f7e816c8a1fae81a1b057b29c45624))
- **pptx:** Leave the notes field alone while a word is composed ([ebac6d1](https://github.com/ChristopherVR/ooxml/commit/ebac6d16aacb36c1ed6400ee45c3f3dbb4c7cdaf))
- **pptx:** Merge each open change once and bound the edit notes ([1726528](https://github.com/ChristopherVR/ooxml/commit/172652851ac33b2045edfcc741fe44fed1d9d199))
- **pptx:** Keep a composed word on the slide it was typed on ([0ff8b92](https://github.com/ChristopherVR/ooxml/commit/0ff8b92a8996c01510d600d0ff52d23a72c1c918))
- **pptx:** Undo shared edits from their notes and never fold notes ([c18ffbf](https://github.com/ChristopherVR/ooxml/commit/c18ffbfeb55bea86f6cc8baf40d4a0b5894d76f1))
- **pptx:** Never undo a collaborator's change and say when undo fails ([b4b0e00](https://github.com/ChristopherVR/ooxml/commit/b4b0e00e03302133d13a1d7c27c2c414aa3a0df9))
- **docx:** Keep comment links and formats exact when editing ([f322f97](https://github.com/ChristopherVR/ooxml/commit/f322f97afec9a0402cf09ed2dd3818d50296b73f))
- **docx:** Keep inexact and lost bookmarks of open stories honest ([7f19b03](https://github.com/ChristopherVR/ooxml/commit/7f19b03a467fb69573d84c78b72f2c6fab8556f6))
- **ui:** Keep file > new from saving over the old file ([3b65a76](https://github.com/ChristopherVR/ooxml/commit/3b65a767f03f8562a875a56da1929650b2499135))
- **docx:** Show that a co-author's content was left out ([e2951ea](https://github.com/ChristopherVR/ooxml/commit/e2951ea03b37d7708e39d74c629f61b6e9d8ff3b))
- **docx:** Look for unsavable shared drawings within a time limit ([5aa7f8f](https://github.com/ChristopherVR/ooxml/commit/5aa7f8f410d52705d35c9ace09fd5fcad5f3e26d))
- **pptx:** Keep a bare picture tile an older room has no fields for ([2aa7a3a](https://github.com/ChristopherVR/ooxml/commit/2aa7a3aa5ef856df5dadd1086c557baa718116f2))
- **pptx:** Keep what others put in a row or comment when undone ([cd94aa3](https://github.com/ChristopherVR/ooxml/commit/cd94aa30a468ba9559580b5b8e74a47955ed5706))
- **docx:** Wait for bevels and cameras before printing 3-D pictures ([81669b0](https://github.com/ChristopherVR/ooxml/commit/81669b00ea86f34bbe6be895bc76f5c46017d28f))
- **docx:** Repeat what a file lacks when it is saved after a copy ([9c7b0e6](https://github.com/ChristopherVR/ooxml/commit/9c7b0e6c5586b6e890b6d71ee15457a6d07247bf))
- **pptx:** Keep file > new from saving over the old file ([bb069bb](https://github.com/ChristopherVR/ooxml/commit/bb069bbe379e19123165a28a02b51b84f6f782c7))
- **pptx:** Ask before new leaves a file or a version comes back ([4bfc6af](https://github.com/ChristopherVR/ooxml/commit/4bfc6af7f4758ddc4e1276519be5344006ecde10))
- **pptx:** Keep a new presentation apart from its old file ([b68ca59](https://github.com/ChristopherVR/ooxml/commit/b68ca595dd7cf9428946cd6a53829d29ca9a4a63))
- **pptx:** Ask about edits made while a new presentation is built ([b530b91](https://github.com/ChristopherVR/ooxml/commit/b530b91f90e6ef11b8fbeddf2d44155c4092a955))
- **ui:** Keep a new document new through signing and events ([10c32e0](https://github.com/ChristopherVR/ooxml/commit/10c32e006400f6b346eb855b79f97a4eca649d76))
- **visio:** Say that a co-author's picture was left out ([b2467f4](https://github.com/ChristopherVR/ooxml/commit/b2467f4ea7a4534ad2272c4e33f285d6f22f76da))
- **ui:** Go on with AutoRecover after signing a document ([b754362](https://github.com/ChristopherVR/ooxml/commit/b754362e9e55ec1143fd3b34d9f75ca65f675550))
- **pptx:** Save only plain links and commands from a shared session ([a3f58d4](https://github.com/ChristopherVR/ooxml/commit/a3f58d4dc08beb812c45c49f4933ced6d58189f4))
- **pptx:** Take a saved new presentation as its own file ([c1a930c](https://github.com/ChristopherVR/ooxml/commit/c1a930c64b7e269447cf1809dec37b0d7c299710))
- **xlsx:** Keep pivot icon rules and tell hosts a copy is no file ([9ecef81](https://github.com/ChristopherVR/ooxml/commit/9ecef81631cbcffbe79760bc5b9cc0e87e1b3cb9))
- **pptx:** Keep the body format and indents of edited paragraphs ([33cb814](https://github.com/ChristopherVR/ooxml/commit/33cb81479fe6afb3d42569423372d73fcdbe11cd))
- **pptx:** Draw an undone paragraph format under text typed since ([341a55a](https://github.com/ChristopherVR/ooxml/commit/341a55a50c429ac31dc40daac464db7bf65760e0))
- **docx:** Compare deeply nested drawings within the stack ([1027921](https://github.com/ChristopherVR/ooxml/commit/1027921b6a9fd25c26ec65fea015a1c92252806a))
- **pptx:** Keep room shapes out of layouts, one record per open deck ([24893bb](https://github.com/ChristopherVR/ooxml/commit/24893bb711e865f53e366e42df8d321b647a470f))
- **visio:** Call shapes the same everywhere in korean ([dd5b90c](https://github.com/ChristopherVR/ooxml/commit/dd5b90ca857d4bd92014ab0341fa17e8e84cd6c0))
- **visio:** Let the page create the viewer element again ([b7d6c1c](https://github.com/ChristopherVR/ooxml/commit/b7d6c1cc099e90acb4297154a16b275672b43168))
- **ui:** Bring the element manifest up to date ([9c0c75c](https://github.com/ChristopherVR/ooxml/commit/9c0c75c921d1393c9e108e49ef947261cb59776a))
- **pptx:** Keep a cleared value and its note from one person ([01629a7](https://github.com/ChristopherVR/ooxml/commit/01629a70427a40465f60c45055515ad11b4fff3f))
- **docx:** Compress the pictures in text boxes ([6069f20](https://github.com/ChristopherVR/ooxml/commit/6069f2007876f203a8a11ee15b4dbe5eb1c2739b))
- **xlsx:** Show a ribbon group again when its commands return ([8e18d51](https://github.com/ChristopherVR/ooxml/commit/8e18d51e91aaef8edacf0148b8a6cc66931d2bcf))
- **docx:** List Draw in Customize Ribbon before it is opened ([2630b58](https://github.com/ChristopherVR/ooxml/commit/2630b58d564d6eef8c3646f8448f1e15db4f6fb7))
- **visio:** Clear the last Customize Ribbon page on opening ([44a4659](https://github.com/ChristopherVR/ooxml/commit/44a4659c6af9a876a8e53b6edc602dbb8eff360d))
- **ui:** Keep one space where a pasted ribbon name breaks ([a2eedff](https://github.com/ChristopherVR/ooxml/commit/a2eedffb68ed753d2988f27f827b49f05044c389))
- **docx:** Name japanese and korean commands as they show ([1c7cf18](https://github.com/ChristopherVR/ooxml/commit/1c7cf18fc6dab561849e3fa4f0abfd56e99f2644))
- **pptx:** Keep the look of words when a diagram is laid out again ([5e475a6](https://github.com/ChristopherVR/ooxml/commit/5e475a628a64e21ec685f8f23e4e0303b2a9c4ad))
- **docx:** Focus the page after a quick part where that is supported ([3b99537](https://github.com/ChristopherVR/ooxml/commit/3b99537babbeb968e692bc65ab615af93a7df1a3))
- **docx:** Keep imported content of a header out of the body ([56a22ad](https://github.com/ChristopherVR/ooxml/commit/56a22add01af356841cc1f69faf99f946a1e7d66))
- **docx:** Draw a shared page whatever its paragraphs hold ([d7adabf](https://github.com/ChristopherVR/ooxml/commit/d7adabf4a41aa4ce9d80e14a6bb42d3e8032ddab))
- **pptx:** Save a move within one whole pixel ([4bbf03f](https://github.com/ChristopherVR/ooxml/commit/4bbf03fa6493a7eece768ff4ba00af9eac7fe1de))
- **pptx:** Keep whole words when a shared text changes twice ([6b40804](https://github.com/ChristopherVR/ooxml/commit/6b40804d835c9356666c87c48af3d614b02acb53))
- **pptx:** Save the format given to every word of a text ([b25dff9](https://github.com/ChristopherVR/ooxml/commit/b25dff9cef8157765d285eb6e91bb924c0c7a46d))
- **pptx:** Keep the notes of older decks once on the notes page ([16783e0](https://github.com/ChristopherVR/ooxml/commit/16783e08ae721fcda9cab0fe8261909db0fe4ca4))
- **ui:** Stop the loading line looping once the viewer left the page ([1c7e882](https://github.com/ChristopherVR/ooxml/commit/1c7e882d1ff4e1c15a754f7effd8b8c4f44395f9))
- **ui:** Free closed viewers that follow the paragraph at the caret ([dd95c6e](https://github.com/ChristopherVR/ooxml/commit/dd95c6e60e88fe11846a372d011bbce7b373fbbf))
- **ui:** Say when a shared PivotTable needs a refresh ([2c59b9f](https://github.com/ChristopherVR/ooxml/commit/2c59b9f1f5f266764d5ac9a4b571c1379efa9d5e))
- **docx:** Check bookmark edges when a building block is put in ([400c7d1](https://github.com/ChristopherVR/ooxml/commit/400c7d187fb77c59d7fd969759b6dafd27fe541e))
- **docx:** Keep dragged paragraphs of a shared document whole ([4bcea43](https://github.com/ChristopherVR/ooxml/commit/4bcea43095ae064bde08b680c07f6f9c86e5fbd3))
- **docx:** Keep bookmarks in blocks an edit takes out and puts back ([67de99f](https://github.com/ChristopherVR/ooxml/commit/67de99fa4ff71183f6bbfb0dbea835208e2dd2df))
- **docx:** Leave a copied paragraph's source alone in a shared document ([f55238c](https://github.com/ChristopherVR/ooxml/commit/f55238c7d3d226bccb6b1c564adf0dcd9760c896))
- **docx:** Repair ids that were repeated before an edit ([e9a3708](https://github.com/ChristopherVR/ooxml/commit/e9a37083ad3f33a3b9bace9283fc93668704075f))
- **docx:** Add text containers only to paragraphs this editor wrote ([1a0bcdb](https://github.com/ChristopherVR/ooxml/commit/1a0bcdba4da6e9032c1d26b15030682eabab8104))
- **docx:** Keep a bookmark only with the text it was on ([252277a](https://github.com/ChristopherVR/ooxml/commit/252277adbb19465a237a0d05b066d78c0f19fee3))
- **ui:** Leave the focus alone when a macro form is closed ([db1186f](https://github.com/ChristopherVR/ooxml/commit/db1186f4747deeac0a0be7da53b2997e1dfd5198))
- **pptx:** Keep a shared chart when an edit made in a gap is undone ([48a2540](https://github.com/ChristopherVR/ooxml/commit/48a25409c31bc374b1608a786616fd76471d06b5))
- **pptx:** Merge an edit made while a table is still arriving ([83b6ac9](https://github.com/ChristopherVR/ooxml/commit/83b6ac99d20ae6f249bf7e0860d4f4eca362c374))
- **pptx:** Undo a deletion with everything the shape had ([c6ec0e5](https://github.com/ChristopherVR/ooxml/commit/c6ec0e512cbd772e89a225c919fbbaae1298c123))
- **pptx:** Read a deck whose table a peer spoiled and took out ([c4932b3](https://github.com/ChristopherVR/ooxml/commit/c4932b3f580691322284728faf139dcbbaafb7f6))
- **pptx:** Open the picked file in angular ([8647d50](https://github.com/ChristopherVR/ooxml/commit/8647d506589f51bc1584ea05139f725eb690e5aa))
- **pptx:** Keep the draw ruler on its place at every zoom in vue ([9125612](https://github.com/ChristopherVR/ooxml/commit/9125612a3cbc5a702d3064c3356cb4e1b5321996))
- **pptx:** Keep the Home paragraph group at its Office height ([a49940b](https://github.com/ChristopherVR/ooxml/commit/a49940baeef3c0ad3c44d3921f0a84180aec3872))
- **pptx:** Keep the slide rail where the user scrolled it ([7c9e0fa](https://github.com/ChristopherVR/ooxml/commit/7c9e0facf532ab6c2a085735df11fbee1afcf257))
- **pptx:** Keep a table that came after the change replacing it ([eaa2273](https://github.com/ChristopherVR/ooxml/commit/eaa22732b60225f76b977679d25fc21b8679da3e))
- **docx:** Draw the last edit of a header before the next story opens ([90808fe](https://github.com/ChristopherVR/ooxml/commit/90808fe3bd27f157d2fd4971f73c04128d71d850))
- **pptx:** Snap a dragged shape in angular as the other viewers do ([ab3a8f4](https://github.com/ChristopherVR/ooxml/commit/ab3a8f4862e6328d86e90504302db902506c48d0))
- **pptx:** Keep the format of the paragraph a deletion leaves ([434dde5](https://github.com/ChristopherVR/ooxml/commit/434dde5dbe766668f010072259d17c09d0748b2b))
- **xlsx:** Keep East Asian text on the baseline of its row ([3a1f0b9](https://github.com/ChristopherVR/ooxml/commit/3a1f0b9a4017238e347f570877b22b67d0c32dac))
- **docx:** Put the caret in a new table's first cell ([8ea1079](https://github.com/ChristopherVR/ooxml/commit/8ea1079424b5019206bc0ac6094c42189dd1d8be))
- **ui:** Style the plain buttons of dialogs and panes ([1280a58](https://github.com/ChristopherVR/ooxml/commit/1280a5812fd6aad7530d414694ed93bf76d23e53))
- **pptx:** Draw every SmartArt item after a layout change ([d52ac58](https://github.com/ChristopherVR/ooxml/commit/d52ac58516a3de7491fdfa89d3d823d68b447c7f))
- **pptx:** Offer only SmartArt layouts that show all the text ([16c7f95](https://github.com/ChristopherVR/ooxml/commit/16c7f95061742ffdca5d9936f78eb8da2f9cc87d))
- **pptx:** Keep the Paragraph buttons on two rows in every font ([63343cd](https://github.com/ChristopherVR/ooxml/commit/63343cd4001a4bcbabd9d2262b9e12cd488a870d))

#### Performance

- **ui:** Load five PowerPoint commands on first use ([289c57c](https://github.com/ChristopherVR/ooxml/commit/289c57c41bb0df806274997dbdcda85a5fde2b13))
- **ui:** Load the Zoom, album and reuse dialogs on first use ([bb60cac](https://github.com/ChristopherVR/ooxml/commit/bb60cac5ae84f1e62b889bfa7a96b9f8c8db67f2))
- **ui:** Keep the other languages of the chart pane out of PowerPoint ([e5d5baa](https://github.com/ChristopherVR/ooxml/commit/e5d5baa38a95789e4a62bde8c9eaa5477ccaf459))
- **ui:** Import the shared controls from their own files in PowerPoint ([505d6b0](https://github.com/ChristopherVR/ooxml/commit/505d6b086cd48a6333130bdd2a7b36f992c0c12d))
- **ui:** Load the slide thumbnail loader with its first call ([54d18d4](https://github.com/ChristopherVR/ooxml/commit/54d18d4101abf7b4edd69e2585afa88b299260f9))
- **ui:** Load the 3D Models and Object pickers when first opened ([4ecc1b0](https://github.com/ChristopherVR/ooxml/commit/4ecc1b0f8cb5c8aca2ca4b283f144f065e7a261f))
- **ui:** Keep the chart Format pane out of the Word, Excel and Visio start ([3f1d860](https://github.com/ChristopherVR/ooxml/commit/3f1d8609e40c8dc4badc40865c2b8a2f7163b1d5))
- **docx:** Load Word's translations only with their language ([20c44ee](https://github.com/ChristopherVR/ooxml/commit/20c44ee3483a0a5750d201d0d3e44f8302dc98e5))
- **pptx:** Build the PowerPoint UI bundle with shorter syntax ([8596124](https://github.com/ChristopherVR/ooxml/commit/8596124e9185b2942d41bff3e1247a6deba78664))
- **pptx:** Export the master undo helpers by name ([6b1daa5](https://github.com/ChristopherVR/ooxml/commit/6b1daa52dbc69b83720d909942bae556dca418a2))
- **docx:** Keep picture and WordArt editing out of the loader ([9d99e2c](https://github.com/ChristopherVR/ooxml/commit/9d99e2c2a4e7c0021be69defb229b36eb1ab7eb0))
- **drawingml:** Move WordArt and picture editing to subpaths ([d677bb9](https://github.com/ChristopherVR/ooxml/commit/d677bb97b70edf614f51ee5e8211ff6bc8fc9ca9))
- **drawingml:** Take WordArt theme fallbacks out of the main entry ([b7ee963](https://github.com/ChristopherVR/ooxml/commit/b7ee963da5f3c4f2a15004256e8ea660f9d468a2))
- **drawingml:** Read WordArt colours with the shared colour reader ([56ae070](https://github.com/ChristopherVR/ooxml/commit/56ae070376387413384015ba99959775540b82ff))
- **docx:** Load text box editing and WordArt handles on demand ([5f63711](https://github.com/ChristopherVR/ooxml/commit/5f63711e0ccb4fef37cece5a5edfff5f6a8af15d))
- **ui:** Load the macro debugger's variable tabs on demand ([6ad9f55](https://github.com/ChristopherVR/ooxml/commit/6ad9f55443504a79a20e4a84d6dca1956cf9d7a4))
- **xlsx:** Load the data analysis dialogs on demand ([95b72dc](https://github.com/ChristopherVR/ooxml/commit/95b72dce1fad508780f195b91b4bc3081182f2d7))
- **ui:** Load the Basic module picker when it is asked for ([998e4b6](https://github.com/ChristopherVR/ooxml/commit/998e4b67df6b182d1d32ffb7eede2e91b326446e))
- **docx:** Load bevels and cameras with the first 3-D picture ([3de6c9f](https://github.com/ChristopherVR/ooxml/commit/3de6c9f71f8f396e3ff39172fa4aba7543d42a8d))
- **docx:** Load the symbol and icon pickers when they are opened ([362635a](https://github.com/ChristopherVR/ooxml/commit/362635a7c3da844bdf1f77f09142848ab5488a80))
- **docx:** Load the cloud places when File > Open shows them ([16674f0](https://github.com/ChristopherVR/ooxml/commit/16674f0946dcf2a68c5607d051957b5f4c15a67b))
- **docx:** Load Restrict Editing and the inspector when opened ([ee0065b](https://github.com/ChristopherVR/ooxml/commit/ee0065b89ab5537510ef567136a800f49c8b83a1))
- **docx:** Keep the symbol picker in the bundle of the controls ([8dd2989](https://github.com/ChristopherVR/ooxml/commit/8dd298937af4c81b70a343934a3d081c8401823e))
- **ui:** Keep group folding and save captions with the controls ([19eb93d](https://github.com/ChristopherVR/ooxml/commit/19eb93d55cde94a5558fec25f294406445d5fb87))
- **docx:** Keep the message bar in the bundle of the controls ([53b899a](https://github.com/ChristopherVR/ooxml/commit/53b899a81792981f58494de287a5bda77936b899))
- **xlsx:** Load the feature list when it is opened ([1f9cb49](https://github.com/ChristopherVR/ooxml/commit/1f9cb49f401f658e614fe387a55970c258762a8b))
- **pptx:** Record only what an undo step deleted ([2f36c3d](https://github.com/ChristopherVR/ooxml/commit/2f36c3dc7d2437b6e4f346f51976ffffdfc47b41))

#### Refactor

- **ui:** Keep the Notes Page surface styles in a stylesheet ([05be16e](https://github.com/ChristopherVR/ooxml/commit/05be16e82737a0df26fbb43a2f42fbb86b9077b1))
- **pptx:** Move the notes segment functions to the core ([9c52cee](https://github.com/ChristopherVR/ooxml/commit/9c52ceea7f91dc0f025b7f0d8a9a5360ec45cca2))
- **pptx:** Share the table line keys and the tag part rules ([f291750](https://github.com/ChristopherVR/ooxml/commit/f291750353800daf9aa02d94526c8b084e3997fc))
- **pptx:** Move the master undo record to the core ([418e9b3](https://github.com/ChristopherVR/ooxml/commit/418e9b332fc3237987c26b2c07a1133c9e8b2edb))
- **docx:** Drop the unused second way to insert rows and columns ([cdea57a](https://github.com/ChristopherVR/ooxml/commit/cdea57a28e62d2dde41b90188f685f90428ff253))
- **drawingml:** Share picture looks and background removal ([5f4d672](https://github.com/ChristopherVR/ooxml/commit/5f4d6728ae3b8a51795a2370ede156c249c374ab))
- **ui:** Share the WordArt glyph envelope ([6048a08](https://github.com/ChristopherVR/ooxml/commit/6048a082baa33c6c409661d59f193b738ead81e9))
- **docx:** Name opening a found story apart from editing one ([beb8617](https://github.com/ChristopherVR/ooxml/commit/beb86175486bb8da8a16f89fa8de8fde7d87250c))
- **pptx:** Shorten the notes caret and the edit notes ([13d4328](https://github.com/ChristopherVR/ooxml/commit/13d4328c0a4a5c567a79705bdf936df2d1c761e2))
- **pptx:** Share the promise check that zone.js needs ([c3ba899](https://github.com/ChristopherVR/ooxml/commit/c3ba8997e290a7443e79b0224cd4d3c1c970b9cc))

#### Documentation

- **xlsx:** List the edit links work that already landed ([79a9fb0](https://github.com/ChristopherVR/ooxml/commit/79a9fb016003ed0a1ee92b414a2df06765116481))
- **pptx:** Describe editing while a deck loads, and its tests ([99fba8e](https://github.com/ChristopherVR/ooxml/commit/99fba8e1c3ad54519a739f844a4d9566c1a241df))

#### Testing

- **collab:** Guard word and excel against reverting a collaborator ([1b0a202](https://github.com/ChristopherVR/ooxml/commit/1b0a2020b7c02bb2b2430a8278aaac95d7205e70))
- **pptx:** Cover angular remote slides during a design preview ([aacaf7d](https://github.com/ChristopherVR/ooxml/commit/aacaf7ddafab1d81cabfaa73318725feb0125ec9))
- **ui:** Animate shapes that are on the slide ([0e6d8ae](https://github.com/ChristopherVR/ooxml/commit/0e6d8aececc7d1daeaadf1beb751e46dffe72e7a))
- **ui:** Load the Notes Page before its round trips ([933ecf1](https://github.com/ChristopherVR/ooxml/commit/933ecf149c1438eb514a02790678f933767a5d72))
- **docx:** Check the range around every inserted paragraph ([59aba12](https://github.com/ChristopherVR/ooxml/commit/59aba1286c9eec89e9dbf2d5fda9219541efbc59))
- **visio:** Type the reflection case of the PDF export test ([b52cb80](https://github.com/ChristopherVR/ooxml/commit/b52cb8004420c492445d73a709f66ae0a6842aa4))
- **docx:** Read the colour of a printed line where it is set now ([54eb81e](https://github.com/ChristopherVR/ooxml/commit/54eb81ead195e75bb25ba2038607c5a574d1ec46))
- **docx:** Register the editor and let a shared room synchronize ([b97ea21](https://github.com/ChristopherVR/ooxml/commit/b97ea21e7e61e025d8aae5b0203ca60de68d90c9))
- **pptx:** Fix the types of the crop and ribbon control tests ([352e98a](https://github.com/ChristopherVR/ooxml/commit/352e98a5667a94c4ff8bdbac78fb07be003481eb))
- **docx:** Define execCommand in the shared picture test setup ([d5e623f](https://github.com/ChristopherVR/ooxml/commit/d5e623f79bd77df27e11c7acfd0a091f8c64ef2b))
- **docx:** Look at the left-out bar before its text without a race ([e44ed9b](https://github.com/ChristopherVR/ooxml/commit/e44ed9b99c5c6f53a7de44ee905826bf560a6f1d))
- Stand on their own stubs and part names ([f8aae57](https://github.com/ChristopherVR/ooxml/commit/f8aae57a6f64004cf76a89c24867a2e857bb0b4e))
- **ui:** Find the japanese and korean strings in the source ([4a3cbfc](https://github.com/ChristopherVR/ooxml/commit/4a3cbfc7dea8cf0866bb374e466005eb031ef516))
- **ui:** Correct expectations written before a first run ([f012b00](https://github.com/ChristopherVR/ooxml/commit/f012b0081a1a0b1ea9b8c941f003b813cb447d6a))
- **ui:** Expect a new paragraph to carry on the format above ([baf166c](https://github.com/ChristopherVR/ooxml/commit/baf166c987239b87f94d446a934d54f60e122a90))
- **docx:** Expect File > Share and Close, and seven languages ([143f095](https://github.com/ChristopherVR/ooxml/commit/143f095523c2ef8246ed1a005aeea9ca7d54c46e))
- **ui:** Correct notes page and print tests that never ran ([2dda083](https://github.com/ChristopherVR/ooxml/commit/2dda083897ec6a66ca21d2c1e7df873b8f32f0e5))
- **ui:** Leave the pick index out of the chart parity hashes ([bc9109b](https://github.com/ChristopherVR/ooxml/commit/bc9109bba0f10bf1e10d8790bc2364a32308ee27))
- **docx:** Give the test documents sections that a file can have ([6d82866](https://github.com/ChristopherVR/ooxml/commit/6d82866c27ea3ce0d5f01aad641ff7eee89f793a))
- **docx:** Follow the open header and note through outside changes ([2b29cb1](https://github.com/ChristopherVR/ooxml/commit/2b29cb123999676f3876e0626a23ef015c1b5ed1))
- **docx:** Give jsdom what the picture and inspector tests need ([89e46f8](https://github.com/ChristopherVR/ooxml/commit/89e46f8e171ae2d0267744b1b302f4d8a1fc4cbb))
- **docx:** Set the page of a shared document as the editor does ([e7767cc](https://github.com/ChristopherVR/ooxml/commit/e7767cc2a7109ed439c7a9968ce4f956eff3ff05))
- **docx:** Fix who comes first when two people move a paragraph ([08ceca2](https://github.com/ChristopherVR/ooxml/commit/08ceca264f3d3c40e0ba127401533003d0af0e7f))
- **pptx:** Clear the editor marker after the ribbon tests ([3195be3](https://github.com/ChristopherVR/ooxml/commit/3195be3270e61e92bb30ba90d9bd084ba5ef2af5))
- **docx:** Let the drops of the shared move tests take place ([67de9dc](https://github.com/ChristopherVR/ooxml/commit/67de9dc04e0886bcbf9509d10db3d0ae0cf067b6))
- **docx:** Delete a column that can go in the bookmark test ([1f3dba8](https://github.com/ChristopherVR/ooxml/commit/1f3dba85395d9716c5bdb1a8618b72f8080637c2))
- **pptx:** Compare shared decks without private notices ([8c7044b](https://github.com/ChristopherVR/ooxml/commit/8c7044b5a7079848422e1c441d7b6676e5df5c04))
- **pptx:** Measure one arrow per list in the Paragraph row ([bd82f87](https://github.com/ChristopherVR/ooxml/commit/bd82f87765a8dd272e84b040e3d29cda38b05d60))

#### Chores

- Merge main into the parity work ([109abe2](https://github.com/ChristopherVR/ooxml/commit/109abe29a3f445c98c101d6e0a85dcde9cf63b87))
- Merge main into the 3.0 work ([caa37ee](https://github.com/ChristopherVR/ooxml/commit/caa37ee25ca04bc3b487fe0a9919f3b686fbaa95))

## [2.23.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.23.1) - 2026-12-22

### Bug Fixes

- **ui:** Leave the focus alone when a macro form is closed ([74311a7](https://github.com/ChristopherVR/ooxml/commit/74311a74cc3ee091c1cf5d368023ee7fd7eaea75))

## [2.23.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.23.0) - 2026-12-22

### Features

- **docx:** Add Phonetic Guide to Word's Home tab ([f72febd](https://github.com/ChristopherVR/ooxml/commit/f72febd82133e8d9aeaa31df34bdecd637a33b01))
- **docx:** Add Text Effects and Typography to Word's Home tab ([1602ace](https://github.com/ChristopherVR/ooxml/commit/1602ace299624fe557b0e97cd338d560b6d9b8f7))
- **xlsx:** Show queries and connections in a task pane ([22777ff](https://github.com/ChristopherVR/ooxml/commit/22777ff5cfb7235e91722031dd42a12b7b9ee6ea))
- **xlsx:** Draw 3-D rotation, extrusion and bevels on shapes ([8ff7182](https://github.com/ChristopherVR/ooxml/commit/8ff71825f319ed9db22c496611b264639aebc952))
- **xlsx:** Switch sheet views while sharing, filter them by colour ([2a124e9](https://github.com/ChristopherVR/ooxml/commit/2a124e95fd92103dbabf91aa1c5ed604b0e74e99))
- **docx:** Edit repeating sections and insert picture controls ([5bebeae](https://github.com/ChristopherVR/ooxml/commit/5bebeae9dd32327b1eeda7ce521c216db05d985f))
- **docx:** Keep, insert and fill nested inline content controls ([a559d5d](https://github.com/ChristopherVR/ooxml/commit/a559d5d5860c88a43e80f8172d9875f455f08116))
- **docx:** Insert and use building block gallery controls ([81b2fdf](https://github.com/ChristopherVR/ooxml/commit/81b2fdf60c0b8828b1bea154ac02ae15a331cdab))
- **vba:** Run forms with choices, lists, spin buttons and scroll bars ([a38ef3e](https://github.com/ChristopherVR/ooxml/commit/a38ef3e04ca8a734ec67e3deb4aeba3aff01a923))
- **pptx:** Open file > new in its own tab in the office app ([5ca6d63](https://github.com/ChristopherVR/ooxml/commit/5ca6d63321c2d2a0a18b6559c4ae4c1337dd24d3))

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
- **docx:** Keep repeating section edits on their item and data ([87afaa4](https://github.com/ChristopherVR/ooxml/commit/87afaa46e936401e04f79ed1ddf24de3e86b0ad6))
- **docx:** Keep ranges and shared edits around replaced controls ([0de12d7](https://github.com/ChristopherVR/ooxml/commit/0de12d7e4f746eb54dcabab9f943fc94fe152910))
- **docx:** Keep the add item button beside right-to-left text ([299d6cc](https://github.com/ChristopherVR/ooxml/commit/299d6cc13ca028afa6bc593f6266e67384111147))
- **docx:** Read the content controls around pictures as those of text ([1d944f7](https://github.com/ChristopherVR/ooxml/commit/1d944f749815616b7440af4aeec159232d200752))
- **docx:** Keep merged cells and nested tables of an inserted table ([a44c1f4](https://github.com/ChristopherVR/ooxml/commit/a44c1f4fc2fc23d5f27edcfe41818388d33bed06))
- **docx:** Leave notes and comments out of inserted building blocks ([b4809a9](https://github.com/ChristopherVR/ooxml/commit/b4809a90933ec67865af744d5ff2d65ff57ed86b))
- **docx:** Refuse item edits in a cell that also holds a table ([a3184c8](https://github.com/ChristopherVR/ooxml/commit/a3184c8b86d884474dd7873747cb76ebbeb3cc77))
- **docx:** Read tables inside the content controls of a cell ([0c9b046](https://github.com/ChristopherVR/ooxml/commit/0c9b046f3281d9d9620fd173120c9dd28cdf5e85))
- **docx:** Keep a table put in a cell of an existing table ([1f14a56](https://github.com/ChristopherVR/ooxml/commit/1f14a566ca05a5afe4c53b27bd452c71b8b44c2b))
- **docx:** Say what an inserted building block leaves out ([8603101](https://github.com/ChristopherVR/ooxml/commit/860310160ef58ed5a6052c5ceb40ca5791bc1458))
- **vba:** Run macros when the form element cannot load ([387799f](https://github.com/ChristopherVR/ooxml/commit/387799f23d8e1a08db1f1b2c2a8387fef5ba6ebb))
- **vba:** Toggle list rows by click and tell drags from track clicks ([06cfaf7](https://github.com/ChristopherVR/ooxml/commit/06cfaf7bda26b6b0bd867cb16bd048aaa2af5c46))
- **vba:** Drop list choices whose rows a macro replaced ([4ebc367](https://github.com/ChristopherVR/ooxml/commit/4ebc367c1ba673973add13326495de1778528aee))
- **vba:** Show chosen form rows and toggles in contrast themes ([4049f99](https://github.com/ChristopherVR/ooxml/commit/4049f99fd50dce558a01c8a210b675d2fa7f5229))
- **docx:** Draw nested table previews from co-authors as text only ([307e6f7](https://github.com/ChristopherVR/ooxml/commit/307e6f73beb627c93543cd86be28f9d668addfbc))
- **docx:** Keep fields that reach outside a document out of pastes ([7df497f](https://github.com/ChristopherVR/ooxml/commit/7df497f20473ec6040df34f25760d0d3c55efad9))
- **docx:** Draw shared field, picture and border values as text ([32a4d1f](https://github.com/ChristopherVR/ooxml/commit/32a4d1f783f5ba8c726d056de7a3b7128dd44235))
- **docx:** Save comment markup only as the own document had it ([fc3a466](https://github.com/ChristopherVR/ooxml/commit/fc3a46678e81b08843d0cea355f1dd7e06dca461))
- **docx:** Save drawing markup only as the own document had it ([d2d9e66](https://github.com/ChristopherVR/ooxml/commit/d2d9e669d702e5d186c9e9f4eaeaf8f1a6012d00))
- **docx:** Check the equations of a shared document before saving ([c92a967](https://github.com/ChristopherVR/ooxml/commit/c92a967c2b61f8189ed31318c8c4c3f340486804))
- **docx:** Check every kept markup of a shared document before saving ([48a1a8e](https://github.com/ChristopherVR/ooxml/commit/48a1a8edb8916d3b97c124ae50c5464c782fdfba))
- **docx:** Ask before opening over unsaved changes ([7dcc100](https://github.com/ChristopherVR/ooxml/commit/7dcc100fcbe7e4d3b36e297935a6757124093ea0))
- **visio:** Ask before replacing unsaved changes ([607e38b](https://github.com/ChristopherVR/ooxml/commit/607e38bc14d7e5e4d706ed9d27247dde661e5edc))
- **docx:** Keep the paragraphs of WordArt edited in the dialog ([cfe1caa](https://github.com/ChristopherVR/ooxml/commit/cfe1caa61cd2152d3a6516a84a2dc646c17851ed))
- **docx:** Show that a co-author's content was left out ([ab75a47](https://github.com/ChristopherVR/ooxml/commit/ab75a4792d13f44733e94a3c29f3e192feed34d9))
- **docx:** Save a shared document without a drawing that fails ([e23c80d](https://github.com/ChristopherVR/ooxml/commit/e23c80d95f3ab216953451548baed54705f6f416))
- **ui:** Keep file > new from saving over the old file ([94bfed0](https://github.com/ChristopherVR/ooxml/commit/94bfed04f02938a24290e6606ed99ca8882f8cc5))
- **ui:** Open the wordart dialog in another window's document ([10a4b8b](https://github.com/ChristopherVR/ooxml/commit/10a4b8b3f1a0b1c95231afdf6656df53b750760b))
- **pptx:** Keep file > new from saving over the old file ([b2478b6](https://github.com/ChristopherVR/ooxml/commit/b2478b6c8e376f3fa9a1bf2308441a7e8d51ce73))
- **docx:** Repeat what a file lacks when it is saved after a copy ([bd3e217](https://github.com/ChristopherVR/ooxml/commit/bd3e21752607b908a0594f84923cc02b6cdfb565))
- **ui:** Keep a new document new through signing and events ([734b971](https://github.com/ChristopherVR/ooxml/commit/734b97171f9e03fdd6c8081292f87aa18ad7ea59))
- **ui:** Go on with AutoRecover after signing a document ([ddfdee4](https://github.com/ChristopherVR/ooxml/commit/ddfdee4018a970b31a191cf9b8c1d81428a1b920))
- **pptx:** Take a saved new presentation as its own file ([2dd34f4](https://github.com/ChristopherVR/ooxml/commit/2dd34f4f22e933a61f6e8d894c8d2372dd49230d))
- **docx:** Compare deeply nested drawings within the stack ([2463e99](https://github.com/ChristopherVR/ooxml/commit/2463e997db41eca88d49ff8051014e469d943e16))

### Performance

- **drawingml:** Keep the 3-D depth table out of the main entry ([2642848](https://github.com/ChristopherVR/ooxml/commit/2642848e9a68cec51cd7534d84ff241619fdd304))
- **docx:** Keep the section data writer in a file of its own ([9462502](https://github.com/ChristopherVR/ooxml/commit/9462502c1455847245bfd29d69e6382f089e4edc))
- **vba:** Load the VBA parser and the form element on demand ([2323d63](https://github.com/ChristopherVR/ooxml/commit/2323d6362469c244f3fde3d5bed24ac20260989f))

### Testing

- **docx:** Set the limited editor up in each test file ([72b27c1](https://github.com/ChristopherVR/ooxml/commit/72b27c1e52c1d8ed1160fa874b5380da185e95e5))
- **docx:** Replace a read-only stub another test file left ([c84d86e](https://github.com/ChristopherVR/ooxml/commit/c84d86e26ab3f215bf7c8aa8184601153804cd20))
- **ui:** Cover comments and editable ranges in every control command ([d23f7c5](https://github.com/ChristopherVR/ooxml/commit/d23f7c53669dd89cbe106417fa46f205579c582f))
- **ui:** Find the last pasted table without findLast ([1708977](https://github.com/ChristopherVR/ooxml/commit/1708977b69ab3317a7889908b02bee51df600914))
- **vba:** Type the list row test ([9610b63](https://github.com/ChristopherVR/ooxml/commit/9610b6361ff4eaae98076ea73e998221471a041c))
- **docx:** Read the colour of a printed line where it is set now ([69543d6](https://github.com/ChristopherVR/ooxml/commit/69543d6cdd81898b139ecf912151b38772f76239))
- **docx:** Register the editor and let a shared room synchronize ([fe27a88](https://github.com/ChristopherVR/ooxml/commit/fe27a88a3df4c536e3127d34b61c96bd143d1915))
- **docx:** Define execCommand in the shared picture test setup ([6d8c889](https://github.com/ChristopherVR/ooxml/commit/6d8c889e81537cfacf31668b93a7d3139d849e9a))
- **docx:** Look at the left-out bar before its text without a race ([b3660ee](https://github.com/ChristopherVR/ooxml/commit/b3660ee644b43033d36da5876e24e80dfd32a01b))
- Stand on their own stubs and part names ([0b90b75](https://github.com/ChristopherVR/ooxml/commit/0b90b75f3d50fb8782d238e72467cdb834856007))

## [2.22.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.22.1) - 2026-12-21

### Bug Fixes

- **docx:** Use native ProseMirror click counts ([b56486e](https://github.com/ChristopherVR/ooxml/commit/b56486e2a66dae8f13ad9a9dc22cdf3fed3ee12e))
- **xlsx:** Scope a header context menu to whole rows or columns ([209c9a2](https://github.com/ChristopherVR/ooxml/commit/209c9a2fda117dbe23bbdf6ee8cd1c8848f622b3))
- **xlsx:** Keep the edge gridlines under overflowing cell text ([9ee54ec](https://github.com/ChristopherVR/ooxml/commit/9ee54ec4a2cc4f26b1b8b1227ec6d9029abd1560))
- **xlsx:** Refresh the grid sink label when the model changes ([ab179ca](https://github.com/ChristopherVR/ooxml/commit/ab179caab738b7872f1022d5a4bb180b377f13f7))
- **xlsx:** Return Enter to the column where a Tab run started ([fd1d5a7](https://github.com/ChristopherVR/ooxml/commit/fd1d5a72fae7ff68f3de9ab32c7b824088786dc1))
- **ui:** Page thumbnails no longer blink while someone types ([54b80cb](https://github.com/ChristopherVR/ooxml/commit/54b80cb3b94b5da1e25242174ec0bc45b6f31dd2))
- **docx:** Keep the whole previous page in a tracked page setup change ([4c312a0](https://github.com/ChristopherVR/ooxml/commit/4c312a0dfd8a2a6901c3da8bdaf87961045affbc))
- **xlsx:** Target the clicked group in header commands ([e40fb9d](https://github.com/ChristopherVR/ooxml/commit/e40fb9d536aeef19bd149ec234ce11c73766bf55))
- **docx:** Keep thumbnail focus as the page count changes ([0a06e92](https://github.com/ChristopherVR/ooxml/commit/0a06e9278dd3e861affed9a9c9e5c5ed41b12cd9))
- **pptx:** Close slide menus when editing is disabled ([eced583](https://github.com/ChristopherVR/ooxml/commit/eced583b16e7e143789d550242a3ec17d3104574))
- **pptx:** Honor hidden slide show commands in presenter controls ([c443df5](https://github.com/ChristopherVR/ooxml/commit/c443df5637eba01c2856176d10c32309794c2753))

### Testing

- **docx:** Guard where a wrapping header or footer float is drawn ([cca362e](https://github.com/ChristopherVR/ooxml/commit/cca362e86978f711a4f079aa19619a7c486c4c76))
- **docx:** Guard Word drawing groups through the group shape ([d156fc4](https://github.com/ChristopherVR/ooxml/commit/d156fc48fa7b97c82663639511564e0804219622))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

### Chores

- **deps-dev:** Bump @types/react ([eb855e3](https://github.com/ChristopherVR/ooxml/commit/eb855e30bbdede7e9c66c4b2be2a1c9b8ba3a3e8))
- **deps-dev:** Bump the development-minor-and-patch group with 10 updates ([87e7ee2](https://github.com/ChristopherVR/ooxml/commit/87e7ee217f58ada3a68bafe8341b79c73275902d))

## [2.22.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.22.0) - 2026-12-20

### Features

- **docx:** Share host clock formats across layout and field updates ([621616e](https://github.com/ChristopherVR/ooxml/commit/621616e60b82e5199c3978819b401b1d5856a3eb))

### Bug Fixes

- **docx:** Resolve relative page references in headers and footers ([06ec730](https://github.com/ChristopherVR/ooxml/commit/06ec730ea612daa31573aed3c4891b0032ec0776))
- **docx:** Resolve page references across header and footer stories ([d0286ae](https://github.com/ChristopherVR/ooxml/commit/d0286aed0f4e0dd51ad9c954682c07c170f7d9b6))

## [2.21.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.21.2) - 2026-12-20

### Bug Fixes

- **word:** Show the selected zoom in the percent field ([fd8f97d](https://github.com/ChristopherVR/ooxml/commit/fd8f97d34691c10fe4cb10dbbb1ca460e4842469))

## [2.21.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.21.1) - 2026-12-19

### Bug Fixes

- **xlsx:** Activate dialog tabs consistently from the keyboard ([3886000](https://github.com/ChristopherVR/ooxml/commit/3886000257ad408ee4d045c283893cd4137a2198))
- **ui:** Handle Escape throughout the Find bar ([0e17f60](https://github.com/ChristopherVR/ooxml/commit/0e17f6006f5c70d9ad9c78283b3023ef30b83490))
- **xlsx:** Refresh Find All results after replacements ([c9ecc90](https://github.com/ChristopherVR/ooxml/commit/c9ecc90c4cf3af50004ac28a8a6106f08303d74c))

## [2.21.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.21.0) - 2026-12-19

### Features

- **pptx:** Start slide shows with command-return shortcuts ([b023839](https://github.com/ChristopherVR/ooxml/commit/b0238390a88bcd01474e1ede0952488d3c6fe1c3))

### Bug Fixes

- **visio:** Keep drawing dimensions in sync with printer paper ([b200317](https://github.com/ChristopherVR/ooxml/commit/b20031759c9bfd22e0fd44aee615ba29f80275f3))
- **word:** Close the navigation pane with Escape from any control ([6b26691](https://github.com/ChristopherVR/ooxml/commit/6b26691faedff86f01af72be44f81aef890ffa6c))

## [2.20.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.20.0) - 2026-12-19

### Features

- **ui:** Add state, lifecycle slots and controller to the binding kit ([700fbb2](https://github.com/ChristopherVR/ooxml/commit/700fbb2fd781968db34aa020e2a31752aabd8cda))
- **docx:** Give every binding the editor's lifecycle handle and events ([280ca54](https://github.com/ChristopherVR/ooxml/commit/280ca54e0d53efbbc07ab6db598d259b5b621a70))
- **xlsx:** Add load, mode and zoom lifecycle to every excel binding ([91951fc](https://github.com/ChristopherVR/ooxml/commit/91951fcbe7deab2731296755dd0d85df1a928963))
- **visio:** Add dirty and mode events, theme props and action states ([5620206](https://github.com/ChristopherVR/ooxml/commit/5620206f0c9d530952595a82221ee260c60d3dfb))
- **teams:** Give the workspace a handle, lifecycle events and blocks ([921e7b5](https://github.com/ChristopherVR/ooxml/commit/921e7b5ff479619c9b2b376c1735585d872445e0))
- **teams:** Run the bindings on the kit's shared state and lifecycle ([085f52e](https://github.com/ChristopherVR/ooxml/commit/085f52eb07783cdf111f5cf1e3ff13a62ac199fc))
- **ui:** Share the Angular signal input decorator in the bindings kit ([5fb5de7](https://github.com/ChristopherVR/ooxml/commit/5fb5de78c9acd3662385ecebf8cd9346f384f0cf))
- **ui:** Add collaboration, defaults and assistant binding entries ([424684a](https://github.com/ChristopherVR/ooxml/commit/424684a91e2eda6b5c9c21a038c03775fedd3e4c))
- **teams:** Add presence, assistant and shared theme hooks ([b3e3668](https://github.com/ChristopherVR/ooxml/commit/b3e366893bb22dc453805d394f76ebc5066b8dbf))
- **automation:** Apply an approved edit as a change to the open file ([15477ee](https://github.com/ChristopherVR/ooxml/commit/15477ee644bd6e90b0c1995c650c335aabc3f105))
- **ui:** Let a binding run host callbacks in a wrapper ([f5f8422](https://github.com/ChristopherVR/ooxml/commit/f5f842251ee1030c295546aee726e6cd11c0884b))
- **pptx:** Choose and reuse custom colours for SVG graphics ([ada5b4f](https://github.com/ChristopherVR/ooxml/commit/ada5b4f2b641ee2c66b00723305516a229c498e5))
- **pptx:** Load shared pictures from the backing package ([58c7e27](https://github.com/ChristopherVR/ooxml/commit/58c7e27a1f118e400bc79a621347fcd53278e7af))
- **xlsx:** Save Show/Hide Note and Show All Notes in the workbook ([25b8bed](https://github.com/ChristopherVR/ooxml/commit/25b8bedb2a2729f5a3174a2581aee862b1d757ee))
- **xlsx:** Fit linear and growth trends in Fill Series ([8b26bd6](https://github.com/ChristopherVR/ooxml/commit/8b26bd644ae63e142e0b9351b61d6183542613bc))
- **ui:** Watch VBA expressions while a macro is paused ([0acf10d](https://github.com/ChristopherVR/ooxml/commit/0acf10db8d870daac2a61c3d7eb50a941b51d3f9))
- **ui:** Add conditions to VBA breakpoints ([1aa3fc6](https://github.com/ChristopherVR/ooxml/commit/1aa3fc6b70a4d449312da07e7ba221340f4a7cca))
- **ui:** Print paused VBA values in the Immediate window ([37a0e07](https://github.com/ChristopherVR/ooxml/commit/37a0e07fe284e3acbb74474d10567ba29fff53b8))
- **pptx:** Add Align Text to the Home paragraph group ([2536a6a](https://github.com/ChristopherVR/ooxml/commit/2536a6a6f1d9aea9175a921f615b1daf293e76c6))
- **pptx:** Add table Select and View Gridlines to Table Layout ([1477aad](https://github.com/ChristopherVR/ooxml/commit/1477aad20c4b390a29ee799a5eaf1689d7acaf04))
- **docx:** Disable formatting commands under formatting protection ([c0d1fbd](https://github.com/ChristopherVR/ooxml/commit/c0d1fbdf2ddd03ba50637b984166af13d65083e1))
- **docx:** Add Change Picture to Picture Format ([cf1e57c](https://github.com/ChristopherVR/ooxml/commit/cf1e57c4f5cd2d1cc0bcb3a81fd4b90a1257d820))
- **docx:** Add Compress Pictures to Picture Format ([73432b8](https://github.com/ChristopherVR/ooxml/commit/73432b84bb9cb56d6c4fcb27d1fb4395dc39e303))
- **pptx:** Add View Color/Grayscale for the editing view ([4062738](https://github.com/ChristopherVR/ooxml/commit/4062738657af920edbcd5a264c846c297807fc27))
- **pptx:** Add Minimum size to the Save as PDF options ([2c09b92](https://github.com/ChristopherVR/ooxml/commit/2c09b92c3e844a9174080e29e73ea15c9cdec304))
- **vba:** Run common worksheet functions through the formula engine ([b6025fa](https://github.com/ChristopherVR/ooxml/commit/b6025fa478750420d9153263fbd881a367865bf0))
- **vba:** Move Excel worksheet functions and Interior to their own entry ([835c393](https://github.com/ChristopherVR/ooxml/commit/835c393a2610dc88f969ec680588e6ef58a4fde6))
- **vba:** Format characters of a cell with Range.Characters.Font ([58e7c9f](https://github.com/ChristopherVR/ooxml/commit/58e7c9f2183f63620c96dcb0cf965a04c076c715))
- **visio:** Check a drawing's own rules and save ignored issues ([038ae21](https://github.com/ChristopherVR/ooxml/commit/038ae216b4635c012e315c84199df6f64cbcc5c8))
- **visio:** Import the rule sets of another drawing ([4ca6dd0](https://github.com/ChristopherVR/ooxml/commit/4ca6dd0239288dbe5e0f48746e607a987fe3b1b7))
- **pptx:** Apply Format pane edits to the whole multi-selection ([ab023e1](https://github.com/ChristopherVR/ooxml/commit/ab023e1d8c2e275f22e1afd93bf15983784c944d))
- **pptx:** Pause and resume a show that advances on its timings ([bc8811c](https://github.com/ChristopherVR/ooxml/commit/bc8811c78ed96512eae88a88129574fe2ebf0de1))
- **visio:** Add a synchronized slider to Pan and Zoom ([9170112](https://github.com/ChristopherVR/ooxml/commit/9170112eb8f70a92811581f8184553c3d576543e))
- **docx:** Open Word Count from the status bar ([8f2d70e](https://github.com/ChristopherVR/ooxml/commit/8f2d70e53e063f1f2e377c01c5c53e029ceee023))
- **teams:** Show matching setting names before help-text matches ([9b538c3](https://github.com/ChristopherVR/ooxml/commit/9b538c3287ef0ee6b3409be4acdfc5f68f0e2d28))

### Bug Fixes

- **teams:** Treat whitespace as an empty tab file search ([f2e4a20](https://github.com/ChristopherVR/ooxml/commit/f2e4a20bd7dbdb703e2848023ad01f7c042e2148))
- **docx:** Lay emoji lines out on Segoe UI Emoji's Windows metrics ([77f6ad4](https://github.com/ChristopherVR/ooxml/commit/77f6ad4aa1c305f6f5010a5634542fe6a6f164be))
- **docx:** Keep emoji in a symbol font run in that font ([7c6da2d](https://github.com/ChristopherVR/ooxml/commit/7c6da2db8e31c6aa8e29b7fbdd448311e20d134d))
- **word:** List Insert Link in keyboard help ([48ac3dd](https://github.com/ChristopherVR/ooxml/commit/48ac3ddc9f2026a67a0307b7344fd88017b67259))
- **teams:** Preserve agenda focus when earlier meetings expire ([d4dfd69](https://github.com/ChristopherVR/ooxml/commit/d4dfd693bc5b94621bbf1cf74e14175e6fc4aae6))
- **word:** Support and document native column break shortcuts ([af6e13c](https://github.com/ChristopherVR/ooxml/commit/af6e13c44da99e7b78577ea4d83b014a5301667c))
- **teams:** Dismiss the Shared workbook form with Escape ([3d53ac2](https://github.com/ChristopherVR/ooxml/commit/3d53ac27dfb499f63b5b5f25f65fd83ee22dd8da))
- **word:** Apply small caps with keyboard shortcuts ([397334a](https://github.com/ChristopherVR/ooxml/commit/397334a48d63adf966e31cf15ad3a0fc72b4d5f6))
- **pptx:** Leave composing keystrokes to IME in Outline View ([ad364b1](https://github.com/ChristopherVR/ooxml/commit/ad364b191cdd6d078c14c8a44e0f1a445e70e620))
- **visio:** Retain hidden ShapeSheet text for editing ([2408296](https://github.com/ChristopherVR/ooxml/commit/240829636414030d0b04928804d4be89b4737801))
- **teams:** Retain activity focus when a new item arrives ([7a5b297](https://github.com/ChristopherVR/ooxml/commit/7a5b297e65e689253c6c30cde0913e5ebfc16393))
- **docx:** Refresh custom date properties on Update Field ([481b921](https://github.com/ChristopherVR/ooxml/commit/481b921d4a4410a7c334e01fc2f879ff51170f33))
- **pptx:** Apply the authored 3D model pre-translation ([c3cb32b](https://github.com/ChristopherVR/ooxml/commit/c3cb32bf5e84d9abe37f2c48e51b63f12a38df70))
- **teams:** Restore the selected conversation focus on compact Back ([f431ac0](https://github.com/ChristopherVR/ooxml/commit/f431ac06aeb826b971a5a94d9826ef2b16595229))
- **teams:** Restore file focus when closing a preview ([44ef8a3](https://github.com/ChristopherVR/ooxml/commit/44ef8a39e820321cc9a42ffda2fbae14cfe1501f))
- **pptx:** Draw the laser pointer as a fixed-size round dot ([37e4437](https://github.com/ChristopherVR/ooxml/commit/37e443722f2a39f630e96769ed9fbbe0bbe6ae46))
- **pptx:** Make the audience window a mirror without show controls ([5b8a094](https://github.com/ChristopherVR/ooxml/commit/5b8a094518dd870ec9dbfd2fbbd6d568896fca17))
- **pptx:** Gate the more-options menu and sorter copy on the host ([135a9b8](https://github.com/ChristopherVR/ooxml/commit/135a9b881bfa93d5402388287c1795775dbed395))
- **ui:** Close copy and read-only gaps in word, excel and visio ([2938169](https://github.com/ChristopherVR/ooxml/commit/29381697ff6a5bece37db72bd950e9e9c5200e2c))
- **docx:** Refuse copy and drag-out of text with copy off ([1012ae8](https://github.com/ChristopherVR/ooxml/commit/1012ae88aaaa96b2c0daca496785491efa809ff8))
- **visio:** Gate field copy, text drags and shape report copy ([218f2b9](https://github.com/ChristopherVR/ooxml/commit/218f2b9538e24a99bf54d2d331eb701a955140d1))
- **xlsx:** Make copy off refuse every copy and hide workbook encryption ([49af157](https://github.com/ChristopherVR/ooxml/commit/49af1570059a57dd6ac3801956b0aa6895c70ce4))
- **pptx:** Mirror presenter ink over the slide in every binding ([cc10d43](https://github.com/ChristopherVR/ooxml/commit/cc10d4399ccbb4e394aecf99faf39924e64a9f5c))
- **pptx:** Follow a broadcast by one rule in every binding ([d1f5770](https://github.com/ChristopherVR/ooxml/commit/d1f5770284320ff3fa1ae4bf31ba0fc7ee389240))
- **pptx:** Gate file info cards and sorter copy on edit and copy state ([668ec76](https://github.com/ChristopherVR/ooxml/commit/668ec761adf2fb5ef439b4b6496383e8656f7aaa))
- **pptx:** Let the phone presenter console draw in every binding ([aa75cbe](https://github.com/ChristopherVR/ooxml/commit/aa75cbef2b0026b0c5e724f1724cf685b91160cf))
- **docx:** Let pictures move inside the document with copy off ([5253051](https://github.com/ChristopherVR/ooxml/commit/525305151d1e65d8435d6ceed26a13b35f0e54e9))
- **xlsx:** Register encrypt workbook as the file.encrypt command ([3cb829d](https://github.com/ChristopherVR/ooxml/commit/3cb829d6a3bdefb9483b5b71444e7b6a6d02ffe8))
- **pptx:** Fit the presenter slide to a phone screen in every binding ([a41b838](https://github.com/ChristopherVR/ooxml/commit/a41b8386791cf7a6e9eae388180b65f6b08d88a9))
- **pptx:** Open the audience window on the presenter's slide ([a03a76e](https://github.com/ChristopherVR/ooxml/commit/a03a76e9c655def9490464beb009a1e3b9281179))
- **pptx:** Show the phone presenter console in svelte and vanilla ([29d7bd9](https://github.com/ChristopherVR/ooxml/commit/29d7bd99669d913d256b33fcdd28164a69c19074))
- **pptx:** Fold the slide show toolbar into a more panel on phones ([c459474](https://github.com/ChristopherVR/ooxml/commit/c459474fdbb9fa626d3b8ff5d898b2989b04e2cc))
- **ui:** Let a narrower StateSpec pass as StateSpec<unknown> ([9633c9c](https://github.com/ChristopherVR/ooxml/commit/9633c9c643ff7dcc33576ddbd8e7bc8f86332cf5))
- **ui:** Render the Solid binding host without a trailing class space ([0f624c9](https://github.com/ChristopherVR/ooxml/commit/0f624c941dc577fd68e930e08aaca0ecc0379978))
- **ui:** Share one Vue handle and keep React state subscriptions ([7f14f56](https://github.com/ChristopherVR/ooxml/commit/7f14f5677c1447d73c459de0e6e75ca2ffe011b0))
- **teams:** Declare Angular signal inputs and follow the shared store ([70b58e6](https://github.com/ChristopherVR/ooxml/commit/70b58e6d2e4e99a5d07d8b7ba5abdfab09da89e7))
- **ui:** Let signal angular components compile ahead of time ([0b9ba95](https://github.com/ChristopherVR/ooxml/commit/0b9ba95c568a758481a7f2593e026252b0175859))
- **docx:** Refresh page references in print layout ([c8197c9](https://github.com/ChristopherVR/ooxml/commit/c8197c9ee5b4c50aca031b132e8353d582f20c8c))
- **docx:** Resolve numeric page references in headers and footers ([176b2ea](https://github.com/ChristopherVR/ooxml/commit/176b2ea86d20c1090200f22a701183c39e75ae42))
- **ui:** Rejoin the room when an unmounting editor left it first ([954ac78](https://github.com/ChristopherVR/ooxml/commit/954ac7847b7bedffde7905bf7e31ab144963db03))
- **ui:** Keep the file's losses and saves through an approved edit ([17f68b5](https://github.com/ChristopherVR/ooxml/commit/17f68b56b6c1d5f625f02dedb0efac61fea021eb))
- **ui:** Tell the Word Share dialog's room from the prop ([208af71](https://github.com/ChristopherVR/ooxml/commit/208af71e674f364a3fca70d684a35f035534a72b))
- **ui:** Follow assistant options that change in place ([cdc692a](https://github.com/ChristopherVR/ooxml/commit/cdc692a453c7849be7ad729ebe4ec1c6e2414033))
- **teams:** Keep a quickly reopened Add a tab dialog open ([b682f51](https://github.com/ChristopherVR/ooxml/commit/b682f515bdaec4f3368a5ba698051a2bea981130))
- **docx:** Read a long line-spacing label in linear time ([744aa08](https://github.com/ChristopherVR/ooxml/commit/744aa080ecf2a4619dd8ad898c31467e60ef9a92))
- **pptx:** Drop the old picture's paths when an image is replaced ([216dd99](https://github.com/ChristopherVR/ooxml/commit/216dd99f5a14c7f806f0b8eaca9535a073106b4e))
- **xlsx:** Show Find All results in the selected reference style ([49d7268](https://github.com/ChristopherVR/ooxml/commit/49d7268cd79c0abc71bdc0dc4d43fe2bd21ce173))
- **visio:** Allow deleting the only page from its tab menu ([ca20b15](https://github.com/ChristopherVR/ooxml/commit/ca20b15d803069ccc27fa6b5d0ce0be4ad69eb5a))
- **xlsx:** Hide a note pinned while its sheet was protected ([710b323](https://github.com/ChristopherVR/ooxml/commit/710b3234f1dd5df094d5cea021a2ca83d8423906))
- **ui:** Use a VBA breakpoint condition as it is typed ([24cf7b8](https://github.com/ChristopherVR/ooxml/commit/24cf7b8da176406316988289fc392b143b5f533c))
- **pptx:** Show a notice when PDF export cannot save ([c550747](https://github.com/ChristopherVR/ooxml/commit/c550747a5282938ee48ff006a66cc0de505335d8))
- **ui:** Keep table gridlines out of every slide show ([8c172a6](https://github.com/ChristopherVR/ooxml/commit/8c172a6235f6665167a1a38d74bf9d2bd32f0b01))
- **ui:** Do not open a Word dialog after its editor was removed ([86197e5](https://github.com/ChristopherVR/ooxml/commit/86197e51a085aea396cbfa9747a9219ece7ea569))
- **docx:** Show mixed selection in Repeat Header Rows ([a593446](https://github.com/ChristopherVR/ooxml/commit/a5934463ef2822be8b275c1ab75418bcb324a87d))
- **docx:** Judge the net change under formatting protection ([b407d5c](https://github.com/ChristopherVR/ooxml/commit/b407d5c839b31a5462b128f7e9f0c1e723b71f87))
- **docx:** Let generated content keep its formatting when it is limited ([be18ab5](https://github.com/ChristopherVR/ooxml/commit/be18ab51d16fee17837ebe27e4280b8b2623ad65))
- **docx:** Announce each refused command under protection ([6859f1a](https://github.com/ChristopherVR/ooxml/commit/6859f1ae83efb2712b02ff49caa4260bcdd9295c))
- **visio:** Keep BOUND limits and resize over formulas by handle ([1846257](https://github.com/ChristopherVR/ooxml/commit/18462572b69bf5e88aff79664d388438feec2a53))
- **ui:** Keep the Home tab width and high contrast in PowerPoint ([ecbaa94](https://github.com/ChristopherVR/ooxml/commit/ecbaa94cc6dbdf922a994db1cfc438303f7989a4))
- **visio:** Keep backgrounds fixed in Reorder Pages ([4a3da6d](https://github.com/ChristopherVR/ooxml/commit/4a3da6d6a934e41b1df1b3727233331f13e2794a))
- **teams:** Keep keyboard focus on live search results ([0a30241](https://github.com/ChristopherVR/ooxml/commit/0a3024116ce37027828e2813d2a37f47c84b2423))
- **docx:** Keep changed, copied and protected pictures safe to save ([eea2a65](https://github.com/ChristopherVR/ooxml/commit/eea2a65e2886d772c44c9a0b8f5f6e8efe3da007))
- **drawingml:** Delete the cropped areas of turned photos ([6b53fba](https://github.com/ChristopherVR/ooxml/commit/6b53fba2e7d2158d4b11ded5b49bfa180cb3588f))
- **pptx:** Keep pictures sharp and small in Minimum size PDFs ([96cce43](https://github.com/ChristopherVR/ooxml/commit/96cce43f942a770e704b8bf9f7420909e8ffb027))
- **pptx:** Keep exports in colour while the view is grayscale ([663b163](https://github.com/ChristopherVR/ooxml/commit/663b1633d2f78b4cebe91d39092283720890ffc8))
- **pptx:** Keep Macros on the View tab beside Color/Grayscale ([001ce53](https://github.com/ChristopherVR/ooxml/commit/001ce53b9de22e375999b4bde2a426d4ebfe6ed8))
- **pptx:** Fold the View tab Window group, with Macros, last ([177bd94](https://github.com/ChristopherVR/ooxml/commit/177bd94dc2ca18b822cd54fe0731e990742f65e4))
- **xlsx:** Report overlong worksheet names without truncating them ([5e0c585](https://github.com/ChristopherVR/ooxml/commit/5e0c585826d75dd4cd4c984b6ee40776e1ea1ca5))
- **vba:** Read ranges in worksheet functions and check them against Excel ([661eea3](https://github.com/ChristopherVR/ooxml/commit/661eea3b6fa3bb3ef37d4585417a75569fc32543))
- **vba:** Format characters of a cell by formatCells, not by the cell lock ([335cb84](https://github.com/ChristopherVR/ooxml/commit/335cb8424e8de126c7e3c48c7e31b8922e4ac6aa))
- **ui:** Free closed Visio viewers and the first Word editor ([e3e9e78](https://github.com/ChristopherVR/ooxml/commit/e3e9e78997367c2099854abc7df02687b7224f20))
- **vba:** Honour disable-macros in an editor attached after loading ([56a468c](https://github.com/ChristopherVR/ooxml/commit/56a468c769d5bc4cad78ecbe2029e295bf723c80))
- **docx:** Reject missing Page Setup measurements instead of applying zero ([466c227](https://github.com/ChristopherVR/ooxml/commit/466c2271b4831a31c5ca8fde773dc4883dfff209))
- **pptx:** Drop :has() from the Color/Grayscale view style ([bb17dcd](https://github.com/ChristopherVR/ooxml/commit/bb17dcd3af13a4e012e485a0a560d17f00eda841))
- **docx:** Check every run property that pasted text carries ([f9e8e2a](https://github.com/ChristopherVR/ooxml/commit/f9e8e2a6c9701619940a2728c7627319a44d71f4))
- **visio:** Keep viewing-only visibility out of Layer Properties saves ([0a91dc7](https://github.com/ChristopherVR/ooxml/commit/0a91dc78e0d57675778a19c248e5984fe531f8c7))
- **visio:** Keep ignored issues and failed checks honest ([270c982](https://github.com/ChristopherVR/ooxml/commit/270c9827e2207b9d71fa78c4fc8ba9ca199baefd))
- **pptx:** Evaluate Format pane multi-selection edits per element ([02d0e55](https://github.com/ChristopherVR/ooxml/commit/02d0e550b8137abcf03ce8bc18ab43d5ddc8bc66))
- **pptx:** Plan Format pane edits alike for every selected element ([b6da5e8](https://github.com/ChristopherVR/ooxml/commit/b6da5e8dd88aaac27d25fe6e6ba0a27caa75ca3e))
- **ui:** Keep typed PowerPoint text when formatting mid-edit ([d907a2d](https://github.com/ChristopherVR/ooxml/commit/d907a2d5865a701cc5424f15707090b8f1ce15a4))
- **ui:** Keep open PowerPoint text in step with the model ([6c75fe5](https://github.com/ChristopherVR/ooxml/commit/6c75fe57d69c5bcff98feeb1ac42d4c2ddbd79ee))
- **ui:** Keep PowerPoint formats and text on the box they were made in ([9108fa5](https://github.com/ChristopherVR/ooxml/commit/9108fa503f6a9de4b859f8b55cb42eeb461242bb))
- **ui:** Keep a bulleted box open when typing follows a format ([67d18e9](https://github.com/ChristopherVR/ooxml/commit/67d18e939c6b82ef48dc4dc5cc615b75c73a4943))
- **ui:** Ignore a held text redraw after its editor closed ([cc2f88f](https://github.com/ChristopherVR/ooxml/commit/cc2f88f70a43fa3a395cc6b4e9a5f75267bb08b4))
- **xlsx:** Honor the workbook date system in Data Validation ([86ddfe2](https://github.com/ChristopherVR/ooxml/commit/86ddfe23b460f1a3f809038b91fb21b13e42b5d4))
- **build:** Exclude the closed-editor test fixture from declarations ([87f7ebf](https://github.com/ChristopherVR/ooxml/commit/87f7ebf9b173948bb300c0bb25fa2bd48d53c1b8))
- **build:** Keep every test fixture out of the ooxml-ui declarations ([0ea8277](https://github.com/ChristopherVR/ooxml/commit/0ea82775e37370458c812ec28e220a65f3a7a675))
- **teams:** Reject meeting times skipped by the local clock ([b59158e](https://github.com/ChristopherVR/ooxml/commit/b59158ea34ccd91b3a944e023b9239ac26349f34))
- **pptx:** Keep Alt shortcuts from changing presentation slides ([8cdb51d](https://github.com/ChristopherVR/ooxml/commit/8cdb51d5356bdfd0010acd4195651ab1e6ec8a3f))
- **visio:** Report invalid PDF page ranges before exporting ([8e49336](https://github.com/ChristopherVR/ooxml/commit/8e49336f87a4ddc6dcb6e31805550fb52c7af908))
- **xlsx:** Distinguish worksheet-scoped names in Go To ([be7debe](https://github.com/ChristopherVR/ooxml/commit/be7debe2eb19e292eea2144f7cd32c8a5e40e2ea))
- **pptx:** Morph layout and master shapes in React and Vanilla ([4df77fb](https://github.com/ChristopherVR/ooxml/commit/4df77fb4b090588db0b0a88cf9f5999628fafc9c))
- **pptx:** Never re-share room media read from host storage ([5f713a4](https://github.com/ChristopherVR/ooxml/commit/5f713a4f7806450d4157e5c5ac38cb6df28307e3))
- **docx:** Preview the fitted page zoom before applying it ([36bdc87](https://github.com/ChristopherVR/ooxml/commit/36bdc87810f6d8b6f73ec3de41aa3c9142552b25))
- **teams:** Match accented settings with unaccented input ([65ce5dc](https://github.com/ChristopherVR/ooxml/commit/65ce5dc969c7c09b62218b49669f5a0f2a1084b6))
- **visio:** Return page setup to the field that needs correction ([7d984de](https://github.com/ChristopherVR/ooxml/commit/7d984de9c349eb3a4960b9ab1edc9dc40605016d))
- **xlsx:** Distinguish an empty manual forecast season from zero ([c424ee9](https://github.com/ChristopherVR/ooxml/commit/c424ee9e697461810574f686e249d42aba7ab01f))
- **docx:** Validate a newly specified row height before applying ([9fbe676](https://github.com/ChristopherVR/ooxml/commit/9fbe676d4530bb15c6ee56b731f498c9b7118c25))
- **pptx:** Leave shifted control shortcuts to the slideshow host ([4a208de](https://github.com/ChristopherVR/ooxml/commit/4a208de77b297043362d20be196787512ddfa870))
- **xlsx:** Focus invalid data validation fields on Settings ([477065b](https://github.com/ChristopherVR/ooxml/commit/477065be8e4892ccd1c0059bf5a2acb1073bc7de))
- **xlsx:** Clear stale selection references in dialog lists ([ef8a403](https://github.com/ChristopherVR/ooxml/commit/ef8a4030986c95e340cc1514f9ce1ae266156941))

### Performance

- **docx:** Load the watermark and inspector dialogs on first use ([347fc12](https://github.com/ChristopherVR/ooxml/commit/347fc12ce72a7a403e4cc48632aebd52fc246b3d))
- **ui:** Split the angular, state and teams block helpers out ([f217641](https://github.com/ChristopherVR/ooxml/commit/f217641b22d9d93cef8d13934c5f6114af40c156))
- **ui:** Keep the pressed gallery style in the PowerPoint sheet ([0055d3f](https://github.com/ChristopherVR/ooxml/commit/0055d3f8dfd5a0c4c09956ab99efabf4b49f4d36))
- **ui:** Load the Word format dialogs on first open ([edb6833](https://github.com/ChristopherVR/ooxml/commit/edb68337dd7df0b469020a70630d35454327699e))
- **ui:** Load the Word format dialogs as one module ([a494f50](https://github.com/ChristopherVR/ooxml/commit/a494f5081d417aae62a11f21ed32b8c7963f228c))
- **drawingml:** Share one PNG writer and load picture metadata lazily ([c9c1834](https://github.com/ChristopherVR/ooxml/commit/c9c1834bafcaac181776579653cc6c9a619bb627))

### Documentation

- Describe approved edits as changes to the open file ([0e8649b](https://github.com/ChristopherVR/ooxml/commit/0e8649bdde0a8676d62eff75bcadc6161f2331a4))
- Move area guidance into nested AGENTS.md files ([a641a2d](https://github.com/ChristopherVR/ooxml/commit/a641a2dd1030838f1bc50752dda7184d10684945))

### Testing

- **pptx:** Verify the documented Narrow table cell margins ([1e8a10c](https://github.com/ChristopherVR/ooxml/commit/1e8a10ceb584a97e56d70827de2bddf8f4d1d5ef))
- **visio:** Expect inserted vertical lists to align left ([d244118](https://github.com/ChristopherVR/ooxml/commit/d244118f7509e3ef23d5bf5b2227d4a6b64465bc))
- **docx:** Paste with an event in the protection tests ([e299f4c](https://github.com/ChristopherVR/ooxml/commit/e299f4c7724dd53002988514ae95c0b6992e77c0))
- **docx:** Remove the execCommand stub two tests left behind ([e2502c3](https://github.com/ChristopherVR/ooxml/commit/e2502c3ca0c9672e5a1c14f0b8a152620da9f264))
- **docx:** Give the tab paste test the text layout it asks for ([1194a6a](https://github.com/ChristopherVR/ooxml/commit/1194a6a1090d105e3ee814ddd8ee5c837b0baa4a))
- **ui:** Stop a finished file's listener tracking for good ([a61e82a](https://github.com/ChristopherVR/ooxml/commit/a61e82a623269d7c3c470d9e4883ab38b0768f07))
- **docx:** Give the table property tests the text layout they ask for ([35c4bc4](https://github.com/ChristopherVR/ooxml/commit/35c4bc4a5ccdea4b715681279bbf4bf91c02f56a))
- **docx:** Hold the clock in the repeated protection notice test ([b032395](https://github.com/ChristopherVR/ooxml/commit/b0323951ad2740b249975a13df6be1174e64275d))

### Styling

- Format the files oxfmt reports ([7c2e1c5](https://github.com/ChristopherVR/ooxml/commit/7c2e1c582d4749f241831ab18ee61d1c03461a0d))

## [2.19.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.19.0) - 2026-12-17

### Features

- **docx:** Insert a column left of a merged cell as word does ([b851ad3](https://github.com/ChristopherVR/ooxml/commit/b851ad3d90b2acd2ea1c2f4ed67315a65f02dae3))
- **docx:** Find in comments, story text boxes, find in and results ([d047799](https://github.com/ChristopherVR/ooxml/commit/d047799e38bc3f047364f9ae5210443a93594981))
- **visio:** Set arrowheads back on routed and curved lines ([7971329](https://github.com/ChristopherVR/ooxml/commit/7971329eea7f07a2593767e637b576540b462ff2))
- **visio:** Read and write the check diagram validation part ([1698890](https://github.com/ChristopherVR/ooxml/commit/169889075caf45dff3da8121ad86e5fbc179387d))
- **ui:** Add table draw borders pen and shading colour commands ([b38e4e8](https://github.com/ChristopherVR/ooxml/commit/b38e4e8d375f9b46820c1fd3e40e1e54a119c6c2))
- **pptx:** Add gradient galleries, stop brightness and picture tiling ([3c355c3](https://github.com/ChristopherVR/ooxml/commit/3c355c361a89c69ca407257e636a22ec9b956b5e))
- **ui:** Reorder and keep the word customize ribbon layout ([a174950](https://github.com/ChristopherVR/ooxml/commit/a17495055cb19fc235ff983061de506426d7c40d))
- **docx:** Add new label and details to word label options ([7a9907f](https://github.com/ChristopherVR/ooxml/commit/7a9907f4abb1ad799e9403c6c13cb8ca7cf7f4c2))

### Bug Fixes

- **ui:** Use office's standard colors row in powerpoint pickers ([76f31eb](https://github.com/ChristopherVR/ooxml/commit/76f31ebd91d77c30fdab3b2c9b644d99ae769518))
- **pptx:** Keep typing and a rich paste as separate undo steps in react ([b0495e2](https://github.com/ChristopherVR/ooxml/commit/b0495e260b51146fd31c70dc524ff23fe25e188d))
- **ui:** Read table border tile paths from the catalogue ([a0f8e55](https://github.com/ChristopherVR/ooxml/commit/a0f8e55b8a95707e745fccef5547f60c75f3b585))

### Testing

- Fix three ci failures from the parity slices ([b639184](https://github.com/ChristopherVR/ooxml/commit/b639184f4cdddefd9a7a2bbc5d8ebdd22cf7d749))

## [2.18.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.18.1) - 2026-12-16

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))
- Bring the product and shared pages in line with the code ([16a608b](https://github.com/ChristopherVR/ooxml/commit/16a608bb34dd1ce54ccef70f811a1a1cc50f7bb4))
- Settle calculated pivot items and the workspace id range ([596eafa](https://github.com/ChristopherVR/ooxml/commit/596eafa09f2b282855d251a37eb3b179d71e6f03))

## [2.18.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.18.0) - 2026-12-16

### Features

- **docx:** Let hosts allow run formatting inside content-locked controls ([d55ccca](https://github.com/ChristopherVR/ooxml/commit/d55ccca2e19e29b2aa4595a19d4cffdcdf267491))
- **pptx:** Follow WordArt arcs in headless SVG exports ([55b897d](https://github.com/ChristopherVR/ooxml/commit/55b897dbadfafb6a0ef2ace11582cdf02950c712))
- **xlsx:** Control PivotChart field buttons by role ([453d566](https://github.com/ChristopherVR/ooxml/commit/453d5664c8ed98661d28eecc350c4153a7b8f9ff))
- **vba:** Navigate and edit rectangular Word and Writer table cells ([17b4413](https://github.com/ChristopherVR/ooxml/commit/17b4413d823c541979d95ffb47607b2c43f6ac6b))
- **xlsx:** Route local edits and selection changes to enabled VBA handlers ([ef63d2e](https://github.com/ChristopherVR/ooxml/commit/ef63d2e91323b469e120831687a7d1a35cbfad8e))
- **xlsx:** Notify VBA once per sheet for committed cell batches ([1f77382](https://github.com/ChristopherVR/ooxml/commit/1f77382ee3f1bad8aaab4385346f4d12aeb93886))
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
- **xlsx:** Choose Basic libraries explicitly when saving an ODS copy ([08a89ea](https://github.com/ChristopherVR/ooxml/commit/08a89eae7f22fdcbbe861d50347cc32a956df53e))
- **word:** Support paragraph alignment and spacing in Word and Writer macros ([c12af27](https://github.com/ChristopherVR/ooxml/commit/c12af27bfb6b383097007828d7fcebfc739b3e99))
- **pptx:** Edit character fonts from PowerPoint and Impress macros ([d0b0038](https://github.com/ChristopherVR/ooxml/commit/d0b0038be2e2c7ceddc80502bbb0a7df273f748d))
- **vba:** Step through macros with breakpoints, call stacks and scalar watches ([22f7705](https://github.com/ChristopherVR/ooxml/commit/22f770557b5df07d058dae136b03434d26d7ec72))
- **word:** Navigate and edit merged table cells in Word macros ([d3cdc65](https://github.com/ChristopherVR/ooxml/commit/d3cdc652286e3305eb5c262edc6ce24b25c8bf16))
- **word:** Resolve Writer cell names and row spans across merged tables ([b116493](https://github.com/ChristopherVR/ooxml/commit/b116493bcfa4c3665bfd17a55115826700095101))
- **word:** Merge and split table cells through undoable macro edits ([da0b69a](https://github.com/ChristopherVR/ooxml/commit/da0b69a31605d0e5c6cac8befe6c892e2fef9190))
- **pptx:** Draw text boxes on the slide in all five viewers ([c445049](https://github.com/ChristopherVR/ooxml/commit/c44504933877f6c792ca22c7c6e5a895919753b5))
- **xlsx:** Paint picture effects and compound worksheet frames ([6113b40](https://github.com/ChristopherVR/ooxml/commit/6113b400f195dcbc565e26eb30ff623a46d0567b))
- **visio:** Compress and auto balance embedded pictures ([a167e4b](https://github.com/ChristopherVR/ooxml/commit/a167e4b62ab02548f5c9f32b57e3db478c6d0fac))
- **pptx:** Size selected shapes in one undo step ([dacbd22](https://github.com/ChristopherVR/ooxml/commit/dacbd22c94062d5614f3b5dd4b5c3f1859c9b0dc))
- **xlsx:** Edit equations inside nested drawing groups ([1f09c4d](https://github.com/ChristopherVR/ooxml/commit/1f09c4d35c8c062c2b9eee518258956fab5c6ad8))
- **pptx:** Edit elements, series and chart types from Chart Design ([5deb71f](https://github.com/ChristopherVR/ooxml/commit/5deb71f2252846249389a37b33fae49b1de26b95))
- **xlsx:** Refresh pivot chart series and category levels ([0d9f326](https://github.com/ChristopherVR/ooxml/commit/0d9f3264fffcfde16596dc410b7e169dc5daa0ac))
- **docx:** Edit picture styles and adjustments from the Word ribbon ([bfcee12](https://github.com/ChristopherVR/ooxml/commit/bfcee12dbf59a9ab71b378231277a7d3b67ce0df))
- **docx:** Compare Word documents from Review and export tracked changes ([332b7bc](https://github.com/ChristopherVR/ooxml/commit/332b7bcfc410aaee1dfe8fcb5ae4e53f2336528d))
- **visio:** Create ordered lists from selected shapes ([2c9275e](https://github.com/ChristopherVR/ooxml/commit/2c9275e4455915bd6de17f1b1cc0978bcda3a2fd))
- **xlsx:** Activate local actions on group members and pivot charts ([d2c6695](https://github.com/ChristopherVR/ooxml/commit/d2c6695626284e570366a74cd9e65a7a4d3ff42d))
- **writer:** Navigate, merge and split table cells with Basic cursors ([87370d8](https://github.com/ChristopherVR/ooxml/commit/87370d88bae5dd1671de861462e90241e29fa0c5))
- **word:** Handle collapsed font changes in Word and Writer cursors ([074070b](https://github.com/ChristopherVR/ooxml/commit/074070b0e1281f00d923afd2b4db098f65422310))
- **vba:** Inspect six more form controls and format Word table ranges ([ca9b579](https://github.com/ChristopherVR/ooxml/commit/ca9b579a41f54360cc38c8991b583348246f68f0))
- **docx:** Mark Print Layout tracked text with its revision id ([c0bd1e8](https://github.com/ChristopherVR/ooxml/commit/c0bd1e8e0ac0c82d47a6ab502bf22ab327edee10))

### Bug Fixes

- **visio:** Navigate Page Setup tabs with the keyboard ([f7efd00](https://github.com/ChristopherVR/ooxml/commit/f7efd00070c6b26032a9b5157e2015dbc2905441))
- **teams:** Return keyboard focus to the pin count after unpinning ([f548041](https://github.com/ChristopherVR/ooxml/commit/f5480413e832db78aa1eb95b9e18aa9427584f01))
- **word:** Insert a nonbreaking space with the keyboard ([d4968e7](https://github.com/ChristopherVR/ooxml/commit/d4968e734cc1ddd1e3331d2268c4465d30ec0c92))
- **teams:** Associate channel name validation with its field ([8fd4ef2](https://github.com/ChristopherVR/ooxml/commit/8fd4ef226337999f898b7b739a9ea2d62cadb442))
- **ui:** Regenerate Visio tab strip manifest metadata ([6cfacad](https://github.com/ChristopherVR/ooxml/commit/6cfacad6cebca15a8f3576ed89f5d5a29d91aa1b))
- **docx:** Format fields in content-locked controls, never hidden text ([b0b8f6b](https://github.com/ChristopherVR/ooxml/commit/b0b8f6b1c60cdefe17a9d300c971a3b38b2e238b))
- **docx:** Track formatting of fields and notes in content-locked controls ([ffb243b](https://github.com/ChristopherVR/ooxml/commit/ffb243bb882a8a7f16daf91adb42e4ff529da6a6))
- **word:** Support keyboard insertion of column breaks ([49563d2](https://github.com/ChristopherVR/ooxml/commit/49563d2305a423889b4241d9fe63190523f9a8f4))
- **visio:** Overlay inspector when editor is narrow ([54ef2a7](https://github.com/ChristopherVR/ooxml/commit/54ef2a784a46f2f638c0dcde1ec6a75b80d53841))
- **teams:** Close threads from a focused message with Escape ([4917ecf](https://github.com/ChristopherVR/ooxml/commit/4917ecf60dc673e7959158355855ef528ea76c09))
- **word:** Open the comment composer from the keyboard ([f7b4a22](https://github.com/ChristopherVR/ooxml/commit/f7b4a22eedd41fdb2fed2bed74567e2588c892d9))
- **visio:** Restore keyboard focus after closing Pan and Zoom ([654d994](https://github.com/ChristopherVR/ooxml/commit/654d9943fbf54576b7ce89c7f73c562ede9ebde1))
- **visio:** Preserve hatch fills and gradient opacity in pdf exports ([ed8733e](https://github.com/ChristopherVR/ooxml/commit/ed8733e8409c97e7237c54997f3eadc2ab9715d5))
- **docx:** Target merged cells across Print Layout rows and pages ([c57de13](https://github.com/ChristopherVR/ooxml/commit/c57de13d2ada8b07e98fe3126587dfddb11be168))
- **docx:** Position floating drawings in Draft and Web Layout ([ef7e590](https://github.com/ChristopherVR/ooxml/commit/ef7e59036dc1e1a5fad79f3e8e2f7b6383ba1f96))
- **visio:** Separate parallel connectors on floating sides ([4aa9f7e](https://github.com/ChristopherVR/ooxml/commit/4aa9f7e3a7d9f58cd341acef4b2d2382f45ab1d1))
- **pptx:** Reload Pareto bins and verify fresh chart templates in PowerPoint ([f7656f4](https://github.com/ChristopherVR/ooxml/commit/f7656f40081aa0be0e4e08d631f12e256763b8b4))
- **visio:** Attach connectors to fixed points on local groups ([dc834c5](https://github.com/ChristopherVR/ooxml/commit/dc834c58a56f50e6dd30e0d52c14bdeb1d3cbd53))
- **docx:** Mark the active paste option and guard unavailable shortcuts ([45d3ac7](https://github.com/ChristopherVR/ooxml/commit/45d3ac79a8ce98e9299a4d6a516cdaee331998dd))
- Set Excel frame dimensions through the DOM and narrow Visio picture types ([d44d0c5](https://github.com/ChristopherVR/ooxml/commit/d44d0c5ae2799567cd09156a530615fb67af4d53))
- **xlsx:** Narrow the SVG target for grouped macro actions ([7354b82](https://github.com/ChristopherVR/ooxml/commit/7354b82725acb100184656fbde1b3fa421aa2215))
- **ui:** Refresh the element manifest and export lists for new commands ([b687793](https://github.com/ChristopherVR/ooxml/commit/b687793ed304c30e85fb947fdee4fabd129f1a06))

### Refactor

- **visio:** Drop parameter properties read only in constructors ([754553c](https://github.com/ChristopherVR/ooxml/commit/754553c9ed7dfadf7c40652d3b5f6b23dd174502))

### Testing

- **ui:** Keep pointer capture a no-op under jsdom 31.2 ([8ad267b](https://github.com/ChristopherVR/ooxml/commit/8ad267b1fdb69d1b2cc3e43521fe524f7e032752))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([5b47e1f](https://github.com/ChristopherVR/ooxml/commit/5b47e1f68b5574b63774d7ca11467335429996b4))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 6 updates ([129a94c](https://github.com/ChristopherVR/ooxml/commit/129a94cc493484b0e3de25768f53a3b765cb1a02))

## [2.17.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.17.1) - 2026-12-14

### Bug Fixes

- **docx:** Keep word's latin default faces out of right-to-left text ([1e98753](https://github.com/ChristopherVR/ooxml/commit/1e987532b05cd1d0d5c535c25ba59ce97c6aee7e))
- **docx:** Measure Symbol bullets at Symbol's widths ([1cd55ce](https://github.com/ChristopherVR/ooxml/commit/1cd55ce05fdb91df96747bd67e196698f28f3b7d))
- **teams:** Retain preview navigation focus at slide boundaries ([aff8d6b](https://github.com/ChristopherVR/ooxml/commit/aff8d6b1cc37aa988dccc833a83d7fb7f7e53330))
- **docx:** Make Word bracket keys change font by one point ([92ccf11](https://github.com/ChristopherVR/ooxml/commit/92ccf117981016233227e3fecc17c9110a05cc0b))
- **teams:** Restore the chosen tab app on Back ([6695d51](https://github.com/ChristopherVR/ooxml/commit/6695d51dd0439ed283f04fa9912ea76f4c39fa0c))
- **visio:** Preserve scrolling keys in Pages tabs ([398d63b](https://github.com/ChristopherVR/ooxml/commit/398d63b8491025593ec5942b6aa6f4db42991617))
- **visio:** Keep fallback presentation keyboard focus ([4300a47](https://github.com/ChristopherVR/ooxml/commit/4300a47e32adab9afda34774120f6626b419f48c))
- **teams:** Clear Settings search before closing with Escape ([807f991](https://github.com/ChristopherVR/ooxml/commit/807f991f0bfcd619a156cfbbfbb240597d82be98))

## [2.17.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.17.0) - 2026-12-13

### Features

- **docx:** Draw one decoration box per line, or one block box ([06b0ae5](https://github.com/ChristopherVR/ooxml/commit/06b0ae545c9fd7868dd954cdabe20312a3dfb1d8))
- **docx:** Materialize Word mention character styles ([d75de34](https://github.com/ChristopherVR/ooxml/commit/d75de34e5584345367619d44d928b05b291be510))
- **pptx:** Export named custom shows to PDF ([38c75da](https://github.com/ChristopherVR/ooxml/commit/38c75da0a7177847fa60e040f525af807e9ace05))
- **vba:** Preserve project edits and extend Office object support ([3d5e2e3](https://github.com/ChristopherVR/ooxml/commit/3d5e2e3ac94b85dd227b47db8deba631fd986bc0))
- **xlsx:** Protect add-ins and extend binary and ODS editing ([c671f95](https://github.com/ChristopherVR/ooxml/commit/c671f959d1ecd33f657a69b586b7a515d2a9529b))
- **docx:** Keep formatting and annotations through document edits ([343625a](https://github.com/ChristopherVR/ooxml/commit/343625afe3e205326eb1585383c48e72456bce7f))
- **visio:** Expand drawing edits and retain diagram dependencies ([39713bc](https://github.com/ChristopherVR/ooxml/commit/39713bc40e551894360417809e4531f535d4f3e6))
- **pptx:** Preserve embedded files and expand export options ([3e12831](https://github.com/ChristopherVR/ooxml/commit/3e12831a184d89eff7819ad1dbcf3e603a9b95ad))
- **docx:** Materialize the native Smart Hyperlink character style ([8f1686f](https://github.com/ChristopherVR/ooxml/commit/8f1686f7a87b40297acc88238182ce8da99dbb4b))
- **docx:** Paint gradient, texture and picture page backgrounds ([853d1f8](https://github.com/ChristopherVR/ooxml/commit/853d1f807301ef7841f23427d9e2d31e1e635407))
- **pptx:** Write by-paragraph builds as one effect per paragraph ([f1caa2b](https://github.com/ChristopherVR/ooxml/commit/f1caa2b6caee750fd4c4ce45e53204525d46409a))
- **xlsx:** Draw the shapes laid over a chart ([3c5d0c3](https://github.com/ChristopherVR/ooxml/commit/3c5d0c37377942080f28241c83f5048abd540241))
- **docx:** Paint pattern page backgrounds ([0f789d4](https://github.com/ChristopherVR/ooxml/commit/0f789d442c6ce6a13412f0a9b0c34ff4ad455ebd))
- **ui:** Show name, rule and validation formulas in R1C1 ([279e866](https://github.com/ChristopherVR/ooxml/commit/279e86622bfd6a0a68be707a3b94bcee077f62c3))
- **ui:** Show conditional formatting operands in R1C1 ([65f49ec](https://github.com/ChristopherVR/ooxml/commit/65f49ecdc5938b27fdb5d42e60f70a3c21f3ba09))
- **ui:** Show value scale formula thresholds in R1C1 ([1861c56](https://github.com/ChristopherVR/ooxml/commit/1861c56fdd93caf50e6dba42d2ddc59377aa79d5))
- **ui:** Show page setup print ranges in R1C1 ([310cb46](https://github.com/ChristopherVR/ooxml/commit/310cb46d45d143c06042c8415f388eb46cdf8e0f))
- **ui:** Consolidate, advanced filter and table ranges in R1C1 ([c479e5a](https://github.com/ChristopherVR/ooxml/commit/c479e5afa396128c3f60d734ef4ff618958155f1))
- **ui:** More range fields in R1C1 ([f7eef5d](https://github.com/ChristopherVR/ooxml/commit/f7eef5d28279c68ceab7c6ffb4056732a7a26967))
- **ui:** Pivot, goal seek, data table and forecast ranges in R1C1 ([eb07117](https://github.com/ChristopherVR/ooxml/commit/eb07117ce9b76218f5e364cf926d9ab1967aa790))
- **ui:** Convert a note from inside its own text in Word ([63ca09a](https://github.com/ChristopherVR/ooxml/commit/63ca09a4f046c24dd5bdadf605a553c071c03f4c))
- **ui:** Add Character Border to Word's Home tab ([3897ad0](https://github.com/ChristopherVR/ooxml/commit/3897ad030b06bc2d96c81a3b7ae22aea45a73290))
- **ui:** Add Cell Margins presets to PowerPoint's Table Layout tab ([40d920a](https://github.com/ChristopherVR/ooxml/commit/40d920a020e91cf5521fc62145700c7e67571359))
- **ui:** Add a Borders drop-down to PowerPoint's Table Design tab ([584baa7](https://github.com/ChristopherVR/ooxml/commit/584baa77d7aa86ab43c38aab951dd23db077406b))
- **ui:** Add a Shading drop-down to PowerPoint's Table Design tab ([a060148](https://github.com/ChristopherVR/ooxml/commit/a060148f50402acb073e33110384786d330ade39))
- **docx:** Set table alignment in Table Properties ([c0b1a11](https://github.com/ChristopherVR/ooxml/commit/c0b1a117e48ab44ba6ab389a39c8a3df29a0bc6d))
- **docx:** Find and replace em and en dashes ([0f31fb5](https://github.com/ChristopherVR/ooxml/commit/0f31fb596b78eda65eb20a53a9cd26599725dcbe))
- **docx:** Edit signed table left indents ([1ae6b99](https://github.com/ChristopherVR/ooxml/commit/1ae6b994633315ef07eb7127e55374e0b0e88d25))

### Bug Fixes

- **deps:** Align published emf-converter caret ranges ([9a820e0](https://github.com/ChristopherVR/ooxml/commit/9a820e0d7c0508257b7c231684884b10f7f51f51))
- **pptx:** Keep path-number digits out of optional regexp groups ([ce663e6](https://github.com/ChristopherVR/ooxml/commit/ce663e62d6fb5e37620cac844f31ae0d50cdd481))
- **docx:** Mark tracked text in print layout with draft view classes ([3d59a84](https://github.com/ChristopherVR/ooxml/commit/3d59a847dcae204005aa18e0fa1e8d060a071bb6))
- **docx:** Mark deleted and inserted drawings in print layout ([c2e3f8b](https://github.com/ChristopherVR/ooxml/commit/c2e3f8be5caef93bc0dc4d78abaffe5fe93c575b))
- **teams:** Restore focus when canceling workbook creation ([1ce9f59](https://github.com/ChristopherVR/ooxml/commit/1ce9f59e74eedd48b52f9ad037b05bd94e5f85d7))
- **docx:** Preserve native behavior for three legacy built-in styles ([e5dd5da](https://github.com/ChristopherVR/ooxml/commit/e5dd5daa60528a6fd0a0427264eaf163bdf075c1))
- **pptx:** Keep detached connector ends detached after save ([5032725](https://github.com/ChristopherVR/ooxml/commit/50327251886f7a8de0991808a8de2df928f30eca))
- **teams:** Honor touch targets for pinned message jumps ([6ef588d](https://github.com/ChristopherVR/ooxml/commit/6ef588dd7f19d445395ca93fc313f624c3c08a84))
- **teams:** Keep keyboard focus after discarding a draft ([9fecdeb](https://github.com/ChristopherVR/ooxml/commit/9fecdeb755f6d3a77e130b629c90a55372251a98))
- **docx:** Materialize the native List Number style ([93d5683](https://github.com/ChristopherVR/ooxml/commit/93d56832294b5e79426903cef6ce00a5ee0167f9))
- **teams:** Close pinned messages with Escape ([61c7353](https://github.com/ChristopherVR/ooxml/commit/61c7353385f44a3dd103040d4c2a37b4d44aef2c))
- **docx:** Materialize the numbered list style family ([a1af7b9](https://github.com/ChristopherVR/ooxml/commit/a1af7b9c5894d4096d5a2b41959d71091ad7d5c7))
- **teams:** Preserve focus when followed thread rows disappear ([e0754c7](https://github.com/ChristopherVR/ooxml/commit/e0754c709ae06c5b1904afc8e7ec279a41c83e92))
- **teams:** Expose today's calendar date to assistive technology ([77987b6](https://github.com/ChristopherVR/ooxml/commit/77987b60a4808c1ce4fa1ecefa8a164417496c26))
- **xlsx:** Preserve Excel add-ins through edits and saves ([5322e49](https://github.com/ChristopherVR/ooxml/commit/5322e4916fdc2fca9a7868c4ec241b455a972260))
- **xlsx:** Protect VBA and add-ins when saving OpenDocument copies ([44015ff](https://github.com/ChristopherVR/ooxml/commit/44015ffff12bdacf59fa14d35c499abad4482c14))
- **docx:** Undo delayed comment changes with their text edit ([77c4bc8](https://github.com/ChristopherVR/ooxml/commit/77c4bc842f7cd5c5b1887ece382e36306db524bd))
- **teams:** Keep packaged styles under budget ([7f6af53](https://github.com/ChristopherVR/ooxml/commit/7f6af5369bf2bcc1d5c2676cd11fb6200e1d22b8))
- **pptx:** Follow changes to solid slide background fills ([2090b7b](https://github.com/ChristopherVR/ooxml/commit/2090b7b6adb2386fca6bedd4ba7bb0dc8e9386b2))
- **pptx:** Align slide-backed gradient shapes to the stage ([20627e5](https://github.com/ChristopherVR/ooxml/commit/20627e54000229814ed9058457b2cee8088cb48c))
- **teams:** Restore people search focus after removing a selection ([8adc55f](https://github.com/ChristopherVR/ooxml/commit/8adc55f2140d2d9befd77051093882ecf2bd5afc))
- **teams:** Keep focus when Activity read controls disappear ([3421f44](https://github.com/ChristopherVR/ooxml/commit/3421f44569b56fa62e72c272897d9e0bd4f040ad))
- **teams:** Match equivalent Unicode names in people search ([a37e668](https://github.com/ChristopherVR/ooxml/commit/a37e668a8f8af0a87e147d5b571a20ede8dc1494))
- **ui:** Keep failed saves dirty and confirm successful saves ([cf38d24](https://github.com/ChristopherVR/ooxml/commit/cf38d24556f824c8bd36b0be734d38d3a1df5b26))
- **ui:** Tile picture pdf exports past the browser canvas cap ([e8d8e24](https://github.com/ChristopherVR/ooxml/commit/e8d8e24d921aa85476903127ba610147c3e3b751))
- **teams:** Keep status message drafts during IME confirmation ([9746bf5](https://github.com/ChristopherVR/ooxml/commit/9746bf5eda3cd52a6d933422c253a239ce745551))
- **teams:** Reset people search when reopening New chat ([a541bf9](https://github.com/ChristopherVR/ooxml/commit/a541bf9684dcd2106b69d8b0a508db5a4737e0e5))
- **teams:** Distinguish same-title agenda join buttons by time ([6723369](https://github.com/ChristopherVR/ooxml/commit/672336999becfa4672ce14c52eaefe96d945d2a6))
- **ui:** Allow only data, blob and http(s) sources for pptx media ([0e1b913](https://github.com/ChristopherVR/ooxml/commit/0e1b9136ed86aeef2e30e8a76b37f9f2b7820361))
- **teams:** Keep profile open while the input method handles Escape ([35fe583](https://github.com/ChristopherVR/ooxml/commit/35fe583808fc861a316ef3eee73dd69ef8a69e59))
- **teams:** Keep workspace Settings open during input method Escape ([7905dea](https://github.com/ChristopherVR/ooxml/commit/7905dea9578d8f358cbc36d41351613b4ef00420))
- **teams:** Distinguish pinned-message removal controls ([f6b37b4](https://github.com/ChristopherVR/ooxml/commit/f6b37b40bb80f308e92bd59c2a1a5a7e428fcbf0))
- **pptx:** Keep resource consent separate from URL admission ([c5a4251](https://github.com/ChristopherVR/ooxml/commit/c5a425100ec52d6a6c889e17441509c47aaa8119))
- **ui:** Let a PowerPoint cell's own No Fill hide the band fill ([291c99d](https://github.com/ChristopherVR/ooxml/commit/291c99dab50e291d485a534c9587e22310665826))
- **teams:** Focus Posts after removing the active channel tab ([b15c0e4](https://github.com/ChristopherVR/ooxml/commit/b15c0e41072eeeae31e744b2ca4ea4a2b491547e))
- **pptx:** Restrict embedded object actions to inline files ([9ac324b](https://github.com/ChristopherVR/ooxml/commit/9ac324b2421ac3c61ba82e451b1681b503b8cae6))
- **teams:** Focus the next channel after archiving ([a944398](https://github.com/ChristopherVR/ooxml/commit/a944398381ced7f1e156930a4a1d738366eca407))
- **docx:** Preserve underline patterns in review comments ([27cba3e](https://github.com/ChristopherVR/ooxml/commit/27cba3e2d617365103259bdf3a9f2bb35fb0e8d9))
- **teams:** Announce when message search has no matches ([4cdcd4a](https://github.com/ChristopherVR/ooxml/commit/4cdcd4a8b29f351d7b868a01a1d14cf9be5df2ce))
- **pptx:** Validate image sources before canvas effects ([fddc344](https://github.com/ChristopherVR/ooxml/commit/fddc344a52ef3be841f85b2f5a5216066bbb7c15))
- **xlsx:** Honor Excel cell error settings in print ([b3f3373](https://github.com/ChristopherVR/ooxml/commit/b3f3373d0bb23826ac1713250573b7a4a02ad8cf))
- **teams:** Keep focus in recurring meeting choices ([b9960f5](https://github.com/ChristopherVR/ooxml/commit/b9960f53b42682d4948f7cac8221afbb134ed627))
- **xlsx:** Parse chart overlays as SVG before mounting ([4f7357c](https://github.com/ChristopherVR/ooxml/commit/4f7357c75caa0f26f89b5cd20f56493e1257ad37))
- **teams:** Focus the filename when opening a preview ([8f39542](https://github.com/ChristopherVR/ooxml/commit/8f39542d5bb62940a6af05aa079364dc0652b0df))
- **docx:** Report missing document variables on field update ([3d350e8](https://github.com/ChristopherVR/ooxml/commit/3d350e8b62a2450f03d9038e8318020baaa792d2))
- **teams:** Expose selected quick reactions ([4bc488e](https://github.com/ChristopherVR/ooxml/commit/4bc488e03f16f54c604744014e93472de24b0db4))
- **pptx:** Retain instant authored fades ([b30aa0c](https://github.com/ChristopherVR/ooxml/commit/b30aa0c57cee7d755d8a6a01541e866a970b4adc))
- **teams:** Dismiss the emoji picker with Escape ([a63d37f](https://github.com/ChristopherVR/ooxml/commit/a63d37fdb51b1b459e6c4a72bf376e23515bbb5c))
- **teams:** Identify channels in Calls button names ([2ad663b](https://github.com/ChristopherVR/ooxml/commit/2ad663b2c7969282d75b37c12574d2a5116b5b0c))
- **teams:** Describe the activity behind read actions ([a69f62b](https://github.com/ChristopherVR/ooxml/commit/a69f62b8e0c1e5b42c79bf9b786928cf9c511486))
- **teams:** Announce when Shared file search has no matches ([331311c](https://github.com/ChristopherVR/ooxml/commit/331311c179e11b0e50019ad22cdbac75979d771a))
- **docx:** Count word typographic spaces as characters ([07d8d03](https://github.com/ChristopherVR/ooxml/commit/07d8d03325073c26044ed4019cb32ef8081801fb))

### Performance

- **teams:** Reuse conversation day labels per message ([0f7c4dc](https://github.com/ChristopherVR/ooxml/commit/0f7c4dc99536d33f3632ea7b260dc12d673bbcf4))
- **pptx:** Index clustered bar point paint overrides ([dc00d3b](https://github.com/ChristopherVR/ooxml/commit/dc00d3bbdb67133e8d30c8faf9f2321d770fe3af))

### Testing

- **docx:** Cover w:shadow on table, cell and page borders ([97b7964](https://github.com/ChristopherVR/ooxml/commit/97b7964230fd1d40714b9964b5effab16afcb1bb))
- **docx:** Cover editing existing comment text ([21b88dd](https://github.com/ChristopherVR/ooxml/commit/21b88dd52bb033356c30b16f0f36880382b94c5d))

## [2.16.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.16.0) - 2026-12-11

### Features

- **docx:** Let hosts limit who resolves and deletes comments ([ef84a5a](https://github.com/ChristopherVR/ooxml/commit/ef84a5abb891eef10642f61b787b5c664fab093c))
- **docx:** Disable Delete Comment on a comment the policy protects ([0189e31](https://github.com/ChristopherVR/ooxml/commit/0189e3110b1846ccb87e9bd2c88c34c0eb2fd0cb))
- **docx:** Shade the content controls a reader can type in ([04d1740](https://github.com/ChristopherVR/ooxml/commit/04d1740488bfa8769ade5e69a50e71f7c5ca21d2))
- **docx:** Let hosts show Word's header and footer cues in Print Layout ([165d786](https://github.com/ChristopherVR/ooxml/commit/165d7868819c5b2f6a8c6735ed5ab45c4861ecf0))
- **docx:** Let hosts limit who accepts and rejects tracked changes ([61f5c77](https://github.com/ChristopherVR/ooxml/commit/61f5c77978f9e21865d5dfa348aa67fe31d84266))
- **docx:** Let hosts keep Track Changes on without protection ([5cb3e98](https://github.com/ChristopherVR/ooxml/commit/5cb3e98c02694d0b56bf988fb432e0c0ebf4ff8f))
- **docx:** Let forced Track Changes save the document's own settings ([1aa8f57](https://github.com/ChristopherVR/ooxml/commit/1aa8f571998e7d7ada9ca45df13ff0df291f3b15))
- **docx:** Report the selection in automation positions ([2b31dcd](https://github.com/ChristopherVR/ooxml/commit/2b31dcd6cf061113161652a131e2cd165ee2d6b3))
- **docx:** Add field shading and host decorations to the editor ([76d4809](https://github.com/ChristopherVR/ooxml/commit/76d48091294c572026ec3bc45928a4220ec834d4))
- **docx:** Give complex fields a fieldInstanceId ([10f1de9](https://github.com/ChristopherVR/ooxml/commit/10f1de9f19beadf8feb686d60704de1d2994607f))
- **teams:** Render numbered Markdown lists ([5d594a9](https://github.com/ChristopherVR/ooxml/commit/5d594a938d7237255a52529a48442608c89ec716))

### Bug Fixes

- **docx:** Drop only source empty runs and keep run metadata ([ad946a9](https://github.com/ChristopherVR/ooxml/commit/ad946a94f5f3a55d5866fb7b8ef2bca12abac302))
- **docx:** Keep the continuation notice height under footnotes before mode 15 ([8c2b4d9](https://github.com/ChristopherVR/ooxml/commit/8c2b4d91cd0dbe40f8f979eb0a26c9dc348b0f82))
- **docx:** Track paragraph marks of pastes and Enter over a selection ([634dfd5](https://github.com/ChristopherVR/ooxml/commit/634dfd50e9f29835e41338a6bd2bc38a54c0a978))
- **docx:** Track whole paragraphs pasted after the last paragraph ([cbdcbce](https://github.com/ChristopherVR/ooxml/commit/cbdcbceba5c2144bd1799cebc199e33044905f15))
- **docx:** Keep bookmarks when accepting a deleted paragraph mark ([978c924](https://github.com/ChristopherVR/ooxml/commit/978c9241245fee2a1af27035117062f0b771aabf))
- **docx:** Place Office fonts' baselines on their Windows descent ([d55d52e](https://github.com/ChristopherVR/ooxml/commit/d55d52e71fc3f6e2b11443e459efed8eef4b19a7))
- **docx:** Take the font table alternate's Windows descent too ([dafdb5d](https://github.com/ChristopherVR/ooxml/commit/dafdb5d9f453bd8a2c572a53ca862618f2b5a7c1))
- **docx:** Give Office fonts their Windows line height in the browser ([ec97260](https://github.com/ChristopherVR/ooxml/commit/ec97260eb3331621655d09ef755e3ad1fb64c5d1))
- **docx:** Keep a font's line when only its alternate is an Office font ([a425b57](https://github.com/ChristopherVR/ooxml/commit/a425b571b867b548c7f9e027cce007bfdbcab6f6))
- **text:** Lay Roboto out on its Windows metrics, as Word does ([73bded3](https://github.com/ChristopherVR/ooxml/commit/73bded3635548bdffe2aa22db08f724cfd4bda8f))
- **docx:** Leave the bookmarks of paragraphs an edit does not touch ([9ae9c98](https://github.com/ChristopherVR/ooxml/commit/9ae9c9801f29ffb78917f7d4930a6d936bfe0690))
- **docx:** Repair field results only where an edit touched them ([d238cac](https://github.com/ChristopherVR/ooxml/commit/d238cacfef7176968767349f122ec89661f381d9))
- **docx:** Keep a paragraph whose notes are only renumbered ([3b0753d](https://github.com/ChristopherVR/ooxml/commit/3b0753da38da35508d697447ba4d9b426625f29d))
- **docx:** Keep a paragraph an edit rebuilt unchanged ([272bdcf](https://github.com/ChristopherVR/ooxml/commit/272bdcf13a6dca2fdec3d4281cf4793e1c90fbda))
- **docx:** Follow the header and footer cue option while a story is open ([6ce50b3](https://github.com/ChristopherVR/ooxml/commit/6ce50b312c87ec8148fb0531cbf447e5bf46c69e))
- **docx:** Give a table copied by Ctrl+drag its own id ([a77dda4](https://github.com/ChristopherVR/ooxml/commit/a77dda4e1640396e31c64e942b4defd96b43ef8e))
- **docx:** Build a copied table from its original's structure ([4bc9e48](https://github.com/ChristopherVR/ooxml/commit/4bc9e48de59b429f032907c5ec96da2d65c1ad95))
- **docx:** Keep Word language ids apart from the BCP 47 check ([fda10f2](https://github.com/ChristopherVR/ooxml/commit/fda10f29684068eac902cb620e04250ac939911c))
- **docx:** Keep another reviewer's change when resolving a tracked row ([444e607](https://github.com/ChristopherVR/ooxml/commit/444e6077b1439be83c652e86f1a76d15038e1d93))
- **docx:** Keep forced Track Changes recording in rooms and stories ([c96c573](https://github.com/ChristopherVR/ooxml/commit/c96c5731941d88a709ed252d48b3005958dd9e34))
- **docx:** Save the shown document's tracking settings in a room ([e2b8654](https://github.com/ChristopherVR/ooxml/commit/e2b865432ca1e803a4dce846740befd699f5b415))
- **ci:** Capture the complete UI package smoke manifest ([538f009](https://github.com/ChristopherVR/ooxml/commit/538f009c54d03df89a73d1dc1f941f7e73d1de07))
- **ci:** Lint for adjacent overlapping regexp runs and fix them all ([ab3627e](https://github.com/ChristopherVR/ooxml/commit/ab3627edc25c5c92ca2955f608babf7bbbc16f0c))
- **teams:** Group Markdown preview list items ([49538e2](https://github.com/ChristopherVR/ooxml/commit/49538e2b844cdb7166e84b810ace4b83af633e58))
- **teams:** Offer retry only for preview load failures ([ef9ec5b](https://github.com/ChristopherVR/ooxml/commit/ef9ec5b2934f3fca8dbf5bd83b8fccb6b8d65d2a))
- **teams:** Expose only the active Shared file sort ([40f7157](https://github.com/ChristopherVR/ooxml/commit/40f7157470f6eda9395dbe7e2c5729d2215f9cab))
- **teams:** Make channel tabs keyboard navigable ([67029b9](https://github.com/ChristopherVR/ooxml/commit/67029b968a020667b4c8bb101725df1d334bd50e))
- **pptx:** Preserve signed slide background crop ([07fb7a2](https://github.com/ChristopherVR/ooxml/commit/07fb7a2f46d473282ea529366ba01dd6d9a2d37c))
- **pptx:** Compose cropped backgrounds with stretch outsets ([fd5cfd6](https://github.com/ChristopherVR/ooxml/commit/fd5cfd690386dad4e255fc1c57f9a6bfe28268ad))

### Testing

- **docx:** Cover the comment resolve policy in the editor ([8d5b838](https://github.com/ChristopherVR/ooxml/commit/8d5b838059781d8d1345640670e3fcb806018626))
- **docx:** Turn tracking on through settings in the bookmark regression ([c977800](https://github.com/ChristopherVR/ooxml/commit/c977800c237c00bba295cbea9c6402882ccdbfe9))
- **docx:** Track the note renumbering tests through document settings ([deee9d4](https://github.com/ChristopherVR/ooxml/commit/deee9d43dae4b5642e46e48cb10f315444ee16c2))
- **docx:** Expect the field id on a parsed complex field result ([91028a6](https://github.com/ChristopherVR/ooxml/commit/91028a6b2a8591b3d150fa0a8c14f40366bb0884))

## [2.15.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.15.0) - 2026-12-10

### Features

- **teams:** Focus message search with the web shortcut ([c7888d5](https://github.com/ChristopherVR/ooxml/commit/c7888d593cd4cbc2137e8e73e63ea1df9ac861ec))
- **teams:** Navigate message search results by keyboard ([a5c6168](https://github.com/ChristopherVR/ooxml/commit/a5c616851dcb25903c4c6539311640dd2fdce36e))
- **teams:** Add Activity feed keyboard shortcuts ([14de2f4](https://github.com/ChristopherVR/ooxml/commit/14de2f4a390be57276991158c9ae33ac3712e743))
- **pptx:** Allow host-managed audience handoffs ([08e33e5](https://github.com/ChristopherVR/ooxml/commit/08e33e5a123db11d7a2b93b9579511a347f10604))
- **teams:** Find shared files by name in workspace search ([e1c773a](https://github.com/ChristopherVR/ooxml/commit/e1c773a492334ef1c3d205aee8b76b5adde560ae))
- **pptx:** Add Shape Format size controls ([b72d7ab](https://github.com/ChristopherVR/ooxml/commit/b72d7ab260c49bc9b51c5ebe38af31b79a128de1))
- **pptx:** Open shape alt text from the format ribbon ([e2c7db4](https://github.com/ChristopherVR/ooxml/commit/e2c7db431569391546dbfe9c2e6ee98caa6031e0))
- **teams:** Focus the active composer by shortcut ([d0330e1](https://github.com/ChristopherVR/ooxml/commit/d0330e1a027c176f3ab7892a1a5ee8ebe93bc760))
- **teams:** Read messages with region and arrow keys ([e29035b](https://github.com/ChristopherVR/ooxml/commit/e29035bb0df21644cd284305ca35694cb4872f3d))
- **docx:** Let hosts choose the fonts the font list offers ([4d977df](https://github.com/ChristopherVR/ooxml/commit/4d977df4a15417bc9e3563ecc92321dd200c440c))
- **docx:** Show built-in style names in the interface language ([769725e](https://github.com/ChristopherVR/ooxml/commit/769725e55e0cf2bd4a396cf8f17106962bbe2064))
- **docx:** Show a built-in style's localized name in Modify Style ([eb9c524](https://github.com/ChristopherVR/ooxml/commit/eb9c52435ecfd78dd7b2176003cc5bb391e28201))
- **pptx:** Let the host carry the audience window hand-off ([cd85727](https://github.com/ChristopherVR/ooxml/commit/cd85727ce5d11eccba21950a60800b3eaa59cfe0))
- **docx:** Atomic fields and a field-select event for hosts ([edfffef](https://github.com/ChristopherVR/ooxml/commit/edfffefc57004a652d42b77d45525ed1d2fc21c5))
- **docx:** Reveal a field or a content control ([159c689](https://github.com/ChristopherVR/ooxml/commit/159c6899436be321d1902bd6916bca941daeca92))

### Bug Fixes

- **teams:** Open drafts in their original conversation view ([a9fe031](https://github.com/ChristopherVR/ooxml/commit/a9fe031d0dca7e4c12fe89a869e97156dad9b2bf))
- **teams:** Close threads with Escape and preserve drafts ([fe11248](https://github.com/ChristopherVR/ooxml/commit/fe11248145c4271fb8e22cbaf811f1bb610d55d8))
- **teams:** Identify followed file threads by filename ([ab4fcdb](https://github.com/ChristopherVR/ooxml/commit/ab4fcdbb9ab2f3762e7fdf37cb451abde0f82b9f))
- **teams:** Describe followed thread actions in context ([1822563](https://github.com/ChristopherVR/ooxml/commit/18225637dcaa8be25135013901ab31c8d6a3c30b))
- **teams:** Publish activity shortcuts in the UI manifest ([384e69f](https://github.com/ChristopherVR/ooxml/commit/384e69f50f7d77cf24d0d6014d25bd60db02a3f1))
- **teams:** Distinguish attachment-only drafts ([6d57b46](https://github.com/ChristopherVR/ooxml/commit/6d57b46d2b7cd71e290003ee59dba8a808e28cd0))
- **teams:** Dismiss workspace search with Escape ([2749c7f](https://github.com/ChristopherVR/ooxml/commit/2749c7f0e6b98562f5ec20c08e62dff346104bad))
- **pptx:** Register the Vanilla presenter session option ([cf251c1](https://github.com/ChristopherVR/ooxml/commit/cf251c1264ee7b03ff4f917382d7a1255ea70cf9))
- **pptx:** Crop stretched slide background pictures ([005c26d](https://github.com/ChristopherVR/ooxml/commit/005c26d2fd4ba9b7128e89b8da587f7ab1671dff))
- **docx:** Keep bookmark edges at one place in the order Word wrote them ([9e15847](https://github.com/ChristopherVR/ooxml/commit/9e1584739099a3d4272b816a5111214688b98c9a))
- **print-layout:** Stop showing the Draft header and footer previews above the pages ([7787fa5](https://github.com/ChristopherVR/ooxml/commit/7787fa542ea3c3ec8ab03ee48603b153e14b0250))
- **docx:** Print a right-to-left section's line numbers on the right ([ad6d50e](https://github.com/ChristopherVR/ooxml/commit/ad6d50ed58111204e5154ff9fd1d47bacc077ad1))
- **docx:** Keep unplaced bookmark markers when other text is edited ([55a8f2b](https://github.com/ChristopherVR/ooxml/commit/55a8f2bcc449fe16f708ba19ac628d883f435dcd))
- **docx:** Track edits in headers, footers and notes ([141367b](https://github.com/ChristopherVR/ooxml/commit/141367b2ba6ef70a6424d48bce33c458b58240c5))
- **docx:** Track inserted and deleted breaks and note references ([c37481c](https://github.com/ChristopherVR/ooxml/commit/c37481c85f51936d733cc210ff8ce657b9afc5fd))
- **docx:** Keep a reviewer's deletion when another deletion covers it ([411717d](https://github.com/ChristopherVR/ooxml/commit/411717da1d7bd95da8926d2529e52ef29cf31655))
- **docx:** Spell the German Footnote Text style name ([#971](https://github.com/ChristopherVR/ooxml/issues/971)) ([1870370](https://github.com/ChristopherVR/ooxml/commit/1870370f72b7459e68b48e40f5acc56545117401))
- **docx:** Keep fields whole in headers, footers and notes ([be641fd](https://github.com/ChristopherVR/ooxml/commit/be641fdb977018e68cc4f63bc8fbc1f2fe332e4a))
- **docx:** Keep line and page breaks that clear floating objects through edits ([187a96b](https://github.com/ChristopherVR/ooxml/commit/187a96b68c2624ecc18299a0c81e8f57f455a99f))
- **docx:** Give legacy East Asian fonts Word's line in the browser ([931f3b7](https://github.com/ChristopherVR/ooxml/commit/931f3b7dcd1d8dc7f64367bdda6426410dde4831))
- **deps:** Keep prosemirror-view on 1.43 for the word editor ([#1009](https://github.com/ChristopherVR/ooxml/issues/1009)) ([2975d9f](https://github.com/ChristopherVR/ooxml/commit/2975d9f5b5df3bc70faab6df769c39c77e782050))
- **docx:** Keep a bookmark around a note reference when notes renumber ([6e6f338](https://github.com/ChristopherVR/ooxml/commit/6e6f3380b60fab0d86e3aaed9fd9c1bf6c55ff6f))
- **docx:** Track inserted and deleted breaks and note references ([9dc821b](https://github.com/ChristopherVR/ooxml/commit/9dc821bd38d2f3a4eb0becb5d869b64a48b07cef))
- **docx:** Track inserted, deleted and dragged inline pictures ([c8dd20a](https://github.com/ChristopherVR/ooxml/commit/c8dd20a45931bf78d60df4e5d08fa5941b2ec5cb))
- **docx:** Keep keyboard caret moves made right after focus ([9369fba](https://github.com/ChristopherVR/ooxml/commit/9369fba9b24c7a2eb0e4c201e811fa82992dc9a5))
- **pptx:** Close code scanning file-system race and escape alerts ([0367cfa](https://github.com/ChristopherVR/ooxml/commit/0367cfa0b19a7b1fda3c3482ddcae350c959799f))
- **docx:** Delete comments whose whole range a resolved change removes ([8979558](https://github.com/ChristopherVR/ooxml/commit/897955886c49bbef876137af596aa47f55f6c7f9))
- **pptx:** Draw on-slide 3-d pies with the shared pie geometry ([384df8c](https://github.com/ChristopherVR/ooxml/commit/384df8c0441ef982154b36038dcb7b4e1670b201))
- **docx:** Paint a behind-text header picture under the header text ([1b293c4](https://github.com/ChristopherVR/ooxml/commit/1b293c4607ac505af6eb5e7f1c3db0ad1fec2108))

### Reverts

- **docx:** Take out #986's story field guards ([599f3d1](https://github.com/ChristopherVR/ooxml/commit/599f3d173971941e66af1f7a1c2e2bd455b98b8b))

### Testing

- **teams:** Narrow the workspace shortcut keyboard event ([17a21a4](https://github.com/ChristopherVR/ooxml/commit/17a21a43b0618a7e994dad7e36c331884e09ad1c))
- **docx:** Let the canvas measurer mock take the faces of a test ([#1022](https://github.com/ChristopherVR/ooxml/issues/1022)) ([6daaa3d](https://github.com/ChristopherVR/ooxml/commit/6daaa3d99961de0cffc0af26eaf9d305f1d3175a))
- **docx:** Fix the sanitising and regex shapes code scanning flags ([70ed263](https://github.com/ChristopherVR/ooxml/commit/70ed2634a4e8000d4f344e14b695f04677e6d1f6))

### Build & CI

- **ci:** Lint the window message and regex shapes code scanning flags ([51d715e](https://github.com/ChristopherVR/ooxml/commit/51d715e6397a890f64c405c60782ea4ec93190f0))

### Styling

- **docx:** Format the earlier-deletion tracking test ([#964](https://github.com/ChristopherVR/ooxml/issues/964)) ([16fedb1](https://github.com/ChristopherVR/ooxml/commit/16fedb18796abef5cd3c2fcf8860986d5bacdfa0))
- **docx:** Format the files merged in sweep w2 ([8312709](https://github.com/ChristopherVR/ooxml/commit/831270906fe0b2045892786b358ec10fd10c9e6d))
- **docx:** Format the note numbering bookmark test ([#1063](https://github.com/ChristopherVR/ooxml/issues/1063)) ([6b8740f](https://github.com/ChristopherVR/ooxml/commit/6b8740ff1f913e24dfd4c3b0f34c809bfb080236))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 16 updates ([75abde9](https://github.com/ChristopherVR/ooxml/commit/75abde939b14d6b21d8dfeeaccef1dd6720eaa35))
- **deps:** Bump prosemirror-view to 1.44.x ([e2c59cc](https://github.com/ChristopherVR/ooxml/commit/e2c59ccc6255a4486532a62e291b87214ccdb81c))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 6 updates ([eeca393](https://github.com/ChristopherVR/ooxml/commit/eeca39314794f966ef934f647fb07b54ebff6dc2))
- **ui:** Regenerate custom-elements.json for composer focusShortcut ([b93dc17](https://github.com/ChristopherVR/ooxml/commit/b93dc1728b72432d47f4537f2120056e5218ad9f))

## [2.14.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.14.0) - 2026-12-08

### Features

- **docx:** Apply a document model to the open editor in place ([c1486a8](https://github.com/ChristopherVR/ooxml/commit/c1486a8697b6b5c714af23543983c4d561ae0467))
- **docx:** Merge in-place model updates ([#873](https://github.com/ChristopherVR/ooxml/issues/873)) ([f060a5c](https://github.com/ChristopherVR/ooxml/commit/f060a5c92f430444283dc1176dfd0f8f8fde5509))
- **xlsx:** Convert workbooks and templates in Save As ([2d96bf1](https://github.com/ChristopherVR/ooxml/commit/2d96bf19e7ddf8193d9fb7bbdccb30f8a59e079e))

### Bug Fixes

- **ui:** Harden PowerPoint and SmartArt name lookups ([0e60773](https://github.com/ChristopherVR/ooxml/commit/0e60773d984cb279a3044cce3c011a4b0e0c86db))
- **docx:** Preserve custom footnote reference marks ([77aa21c](https://github.com/ChristopherVR/ooxml/commit/77aa21ce532b132a229bedd246ca771752aa04bd))
- **teams:** Distinguish overlapping recurring calendar events ([e449deb](https://github.com/ChristopherVR/ooxml/commit/e449deb1c9dfa41cf93518450b3bb47c8e2ce0c3))
- **visio:** Surface file export failures in Office ([c384bd1](https://github.com/ChristopherVR/ooxml/commit/c384bd1cc61be16440312f6e6051bb9e945cb002))
- **teams:** Schedule meetings on the viewed calendar date ([a9c779e](https://github.com/ChristopherVR/ooxml/commit/a9c779e570d00a16f6c803b41ff010b5b4389ac7))
- **teams:** Make calendar days keyboard schedulable ([0579730](https://github.com/ChristopherVR/ooxml/commit/057973027edf266a1161b09c977ba7511aecd6f4))
- **teams:** Keep agenda cutoff aligned with local dates ([eb73720](https://github.com/ChristopherVR/ooxml/commit/eb73720fe3ca1e1eae8660d4a9360f6b321291e0))
- **teams:** Refresh the agenda as meeting times pass ([c581061](https://github.com/ChristopherVR/ooxml/commit/c5810613d518bed9a6d5594af9b7d502be6ccee8))
- **docx:** Check model edits against the mounted document ([3a3cfc4](https://github.com/ChristopherVR/ooxml/commit/3a3cfc4076a2cac78f5d41ff2fed6db4aa8cbbdd))
- **teams:** Focus the exact message selected in search ([08d1636](https://github.com/ChristopherVR/ooxml/commit/08d1636ac1a34699deafde07678088bfc7cc4600))
- **pptx:** Keep unsaved status after recovery snapshots ([f8c905c](https://github.com/ChristopherVR/ooxml/commit/f8c905c2ec5521d05d5435024311eb66c3df42b2))
- **teams:** Preserve meeting times across the repeated hour ([dc4517a](https://github.com/ChristopherVR/ooxml/commit/dc4517a7f392c4e17fd15bd059c8d74eb75b5509))
- **xlsx:** Preserve Excel templates on save ([1def9f9](https://github.com/ChristopherVR/ooxml/commit/1def9f953baf6cdab5efbebaa3e085b8dec52a98))
- **teams:** Resume incomplete shared file uploads ([fa0da14](https://github.com/ChristopherVR/ooxml/commit/fa0da14d0f78044582720d612078b2160901d3a6))
- **teams:** Leave composition keys to the input method ([3d25df5](https://github.com/ChristopherVR/ooxml/commit/3d25df5e4097dd4df68a64e79394865f6c77d11a))
- **docx:** Write an underscore tab leader as characters on the leader grid ([da49e11](https://github.com/ChristopherVR/ooxml/commit/da49e112642f61633589ed2ffc9c3178b95dd603))
- **teams:** Distinguish meeting times across clock changes ([c427a5f](https://github.com/ChristopherVR/ooxml/commit/c427a5f71d60e9746ebba67616f45b332637cbeb))

## [2.13.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.13.1) - 2026-12-07

### Bug Fixes

- **xlsx:** Keep dates across date systems on paste ([7e53a4d](https://github.com/ChristopherVR/ooxml/commit/7e53a4d13dbfc7da8db923c097857dd3b757b26b))
- **xlsx:** Preserve clipboard dates, slicer IDs and printed grids ([53c8ad4](https://github.com/ChristopherVR/ooxml/commit/53c8ad409166a31f5ab6a87cdb158c93a4d2234a))
- **pptx:** Place a new slide's layout by id while a peer edits ([968c9a7](https://github.com/ChristopherVR/ooxml/commit/968c9a7735ef44188ec26e10e2b7584d9bde6ddf))
- **pptx:** Reject stale slide layout artwork during collaboration ([b89d225](https://github.com/ChristopherVR/ooxml/commit/b89d225f56f1194d5cfb99f116e1aef690651e51))
- **ci:** Restore strict table layout typing and explicit header coverage ([a3413d0](https://github.com/ChristopherVR/ooxml/commit/a3413d0b1ae79b0f39dd59bfab7f7f3f2db9b7de))
- **visio:** Read file-supplied names from own properties only ([cc4644d](https://github.com/ChristopherVR/ooxml/commit/cc4644d9b647cba5ffd43e19f8aa249c38a2324e))
- **security:** Integrate own-key guards across Office readers ([ae96c83](https://github.com/ChristopherVR/ooxml/commit/ae96c83c51b234e360cd234f177ed84a6ae08084))

### Testing

- **ci:** Clean up Visio workers and settle React ribbon imports ([590a67e](https://github.com/ChristopherVR/ooxml/commit/590a67e6e4dd134d25238f24e1f77249085bf76c))

## [2.13.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.13.0) - 2026-12-07

### Features

- **ui:** Add the sandboxed VBA run host ([897bf3f](https://github.com/ChristopherVR/ooxml/commit/897bf3f35a2882c5ee2b60721d8cfb7893e7f84d))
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

- **xlsx:** Preserve print titles with continuous page numbers ([465636b](https://github.com/ChristopherVR/ooxml/commit/465636b2418e0f7fc990246a214cd2111c768c7a))
- **vba:** Route PowerPoint ribbon macros through the suite session ([375740e](https://github.com/ChristopherVR/ooxml/commit/375740ec98ff9694ea2fc2c647ac55096c03b947))
- **vba:** Register the Word Macros command and update the editor manifest ([8cfcbee](https://github.com/ChristopherVR/ooxml/commit/8cfcbee687137c500c080a79e65f5668b088c22e))
- **docx:** Restore pagination for omitted headers and Thai forms ([e049250](https://github.com/ChristopherVR/ooxml/commit/e049250466677dca1eb021d6b921fb9842772dc5))
- **docx:** Scale tab leader cells with the tab's character scale ([358bd37](https://github.com/ChristopherVR/ooxml/commit/358bd375c1788b8e75dadc88497bd2f6d3a65db8))
- **docx:** Size tab leader cells with the tab's character spacing ([6f74ff7](https://github.com/ChristopherVR/ooxml/commit/6f74ff7848582f3552018c3c14102ce65d7759b5))
- **ui:** Import macro settings types from controls ([d300f17](https://github.com/ChristopherVR/ooxml/commit/d300f17008e3fcab1b6a4c1935fea5476b61b673))
- **ci:** Restore bundle budgets and PowerPoint ribbon checks ([e83f50d](https://github.com/ChristopherVR/ooxml/commit/e83f50d85c4a00987bb14ef7990f5dd13454cd27))

### Refactor

- **vba:** Share the PowerPoint document session ([5e53e16](https://github.com/ChristopherVR/ooxml/commit/5e53e1623ae204fd954aa263d5a079a659324ff3))

### Testing

- **docx:** Check the rendered spellcheck setting ([3b18e7c](https://github.com/ChristopherVR/ooxml/commit/3b18e7c04713ec8b805021f9eca4152a95cc3e17))
- **ci:** Skip private chunks in UI package smoke tests ([06919f5](https://github.com/ChristopherVR/ooxml/commit/06919f57165c8906c823f597d0a4b9d89d36dca6))
- **docx:** Check an unavailable Word Options category ([cc14c78](https://github.com/ChristopherVR/ooxml/commit/cc14c787094ac392bbb53694efaa2f4911e15dd7))
- **docx:** Isolate lazy Word ribbon locale imports ([cb6b1cd](https://github.com/ChristopherVR/ooxml/commit/cb6b1cdeb03547c233d61ddfeb25e76abe150174))

### Styling

- **vba:** Format the file picker and package documentation ([1b24d4c](https://github.com/ChristopherVR/ooxml/commit/1b24d4cee118685cbc229ca754b82239f7c0136a))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 19 updates ([45c7d76](https://github.com/ChristopherVR/ooxml/commit/45c7d76f6fb405d2f44f5f74c9cba2292c742e40))

## [2.12.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.12.0) - 2026-12-06

### Features

- **xlsx:** Offer Date Filters in the Filter PivotTable Field dialog ([21405a1](https://github.com/ChristopherVR/ooxml/commit/21405a198db69870d07fb49113bcaf692907f981))
- **xlsx:** Edit PivotTables with calculated items ([9286b5b](https://github.com/ChristopherVR/ooxml/commit/9286b5b1dba4be111bef6fb26ddb7fe9594a1768))
- **xlsx:** Edit calculated fields beside groups and grouped report filters ([9512302](https://github.com/ChristopherVR/ooxml/commit/95123024dfd909731fc51bc64d2a4c2d0bef4c9e))
- **xlsx:** Connect one slicer to several PivotTables ([22c1bc9](https://github.com/ChristopherVR/ooxml/commit/22c1bc9958c8016427f5ad28e04b21137e2b0082))
- **ui:** Add Visio's page tab context menu ([d8650e8](https://github.com/ChristopherVR/ooxml/commit/d8650e8c6478766942aa1ef2c8e19acff62f2bef))
- **ui:** Find every ribbon command from Tell me ([8102d5d](https://github.com/ChristopherVR/ooxml/commit/8102d5d44c7eb99ed6171b527082766be5924504))
- **docx:** Add chart styles, colours and quick layout to chart design ([7c95313](https://github.com/ChristopherVR/ooxml/commit/7c95313eecea25cdb6964cb14b0edaa06d8cf83a))
- **ui:** Move bookmarks with their text and show them like word ([2787fc4](https://github.com/ChristopherVR/ooxml/commit/2787fc4f0893b19ad9c56099c6b706fa22e371c0))
- **ui:** Add Word's field keys, Update Field menu and Field dialog ([ef2c523](https://github.com/ChristopherVR/ooxml/commit/ef2c5230421f4a41a56ac2c25fe43cfc4119213d))
- **ui:** Update fields before printing and list the field keys in help ([bfc4755](https://github.com/ChristopherVR/ooxml/commit/bfc4755c63c4e8c606101131f9548d9c7135d4c5))
- **ui:** Add delete and insert cells and split several cells in word ([664ef71](https://github.com/ChristopherVR/ooxml/commit/664ef715894eb095370fc2bf5d761a444fe8c422))
- **ui:** Shift cells left and right and edit uneven tables in word ([cc5ea74](https://github.com/ChristopherVR/ooxml/commit/cc5ea7420081a33e942f7f7fa534fd1fe139b66d))
- **docx:** Track and review section and table property changes ([91180aa](https://github.com/ChristopherVR/ooxml/commit/91180aa7dbf1e2fe3800af8d0965dfde6e0295db))
- **docx:** Draw picture borders, effects, groups and floats like Word ([81e369d](https://github.com/ChristopherVR/ooxml/commit/81e369db93f1f460183278390c1059f5d71a666e))
- **docx:** Store theme references from word's theme colors ([b1209b7](https://github.com/ChristopherVR/ooxml/commit/b1209b770831d9ec0a2947ec60828af506c0d3c3))
- **docx:** Record and review table formatting as Formatted Table ([304ef1e](https://github.com/ChristopherVR/ooxml/commit/304ef1ed4b9368008598b2f66f1ec29d358ab44d))
- **docx:** Show formatting balloons and filter markup like Word ([2b31f05](https://github.com/ChristopherVR/ooxml/commit/2b31f05bb0bd996df0bf6384f90b90982522063d))
- **docx:** Draw picture inner shadows in PDF and 3-D in the editor ([f70ea15](https://github.com/ChristopherVR/ooxml/commit/f70ea156591978510c5bbd910fa3a9b9c9221fef))
- **docx:** Wrap and place floating drawings like Word while editing ([c85d64c](https://github.com/ChristopherVR/ooxml/commit/c85d64cef52d4567d0cbd4b32585f903d1cc2785))
- **docx:** Crop pictures with handles, to a shape and to an aspect ratio ([510a32e](https://github.com/ChristopherVR/ooxml/commit/510a32ea4955d7ecff300ed215e23559dba7fb9d))
- **docx:** Theme colours in the font, border and page colour dialogs ([0b7e406](https://github.com/ChristopherVR/ooxml/commit/0b7e4069722d8f51ebeece0eaa76cd170ecba865))
- **docx:** Offer latent built-in styles as Word 16 does ([e1ab23d](https://github.com/ChristopherVR/ooxml/commit/e1ab23d3a9298c9253717dc55b28b0a6ad0bde3d))
- **docx:** Track inserted and deleted table rows as word does ([31b23f9](https://github.com/ChristopherVR/ooxml/commit/31b23f9a57a2e7da041e7e8e7ceb926ecd303579))
- **docx:** Read, show and resolve legacy list-number changes ([3b58b72](https://github.com/ChristopherVR/ooxml/commit/3b58b728503353d05ea9c926c76c1d67cac216d1))
- **docx:** Draw picture bevels and camera turns in PDF export ([0097c51](https://github.com/ChristopherVR/ooxml/commit/0097c516cc94cd6c1ee423a5388d4a3d83739caf))
- **docx:** Select and edit one member of a drawing group or canvas ([f49a914](https://github.com/ChristopherVR/ooxml/commit/f49a9144bdf6d9ec8740589dab5171b7d8f03bcd))
- **ui:** Add the shared VBA elements as ooxml-ui/vba ([f88f690](https://github.com/ChristopherVR/ooxml/commit/f88f690808992bb239aaa98d83b163ea9093aecb))

### Bug Fixes

- **ui,opc:** Close the gaps the security lint found ([6ed5dd9](https://github.com/ChristopherVR/ooxml/commit/6ed5dd9b82ccb223f465250a5fcefbad74ee6edd))
- **docx:** Restore navigation pane labels and typing model fast path ([397af34](https://github.com/ChristopherVR/ooxml/commit/397af34e5ab781783875f2e7250dad9694acb828))
- **visio:** Keep a touch pan running through canvas redraws ([92cd597](https://github.com/ChristopherVR/ooxml/commit/92cd59747cf4f3d7363994583554738352c20057))
- **drawingml:** Take emf-converter 5.0.9 for blank EMF+ text lines ([b0a3b25](https://github.com/ChristopherVR/ooxml/commit/b0a3b255907c8793fec35ac8064b07afcca924b3))
- **docx:** Wrap WordArt text boxes, then warp them in the PDF export ([18776f8](https://github.com/ChristopherVR/ooxml/commit/18776f846e9799c34376cd1c71803e7d2b55ce62))
- **ui:** Lay out Excel File > Info like Word's ([4d37d2a](https://github.com/ChristopherVR/ooxml/commit/4d37d2a9fd4560731ac7ffd0725c1ed0d55c2185))
- **ui:** Narrow the PivotTable value filter kind beside date filters ([a83d3e3](https://github.com/ChristopherVR/ooxml/commit/a83d3e38ee2174888f5524f4b0de62864e9711ec))
- **ui:** Open ribbon drop-downs under their control in the suite ([bb3c65e](https://github.com/ChristopherVR/ooxml/commit/bb3c65ee058d896c8aa7aa5d7003e43cab51a9f4))
- **ui:** Keep collapsed ribbon groups and Visio popups on their anchors ([4f40a0b](https://github.com/ChristopherVR/ooxml/commit/4f40a0b328e3c1a0040886dd794089ebc344a495))
- **docx:** Keep the context menu open after a right click scrolls ([bdf097e](https://github.com/ChristopherVR/ooxml/commit/bdf097e6a591ebfa2a85f7e544e0dc2a5bd8d36d))
- **ui:** Keep ribbon drop-downs inside the window and on their control ([0c63aa6](https://github.com/ChristopherVR/ooxml/commit/0c63aa6e76bcf6fae895d0da10c8e351d4853e5a))
- **ui:** Show folded ribbon groups whole, in the top layer and in view ([c645c53](https://github.com/ChristopherVR/ooxml/commit/c645c53fd1205bfd75e935748543729649a6ce6f))
- **docx:** Style the table style gallery and name Rows & Columns ([3920786](https://github.com/ChristopherVR/ooxml/commit/39207860d1c307e67c8e308ff54e3f2063d88d06))
- **docx:** Give focus back to the ribbon when a Mailings dialog closes ([1a4597c](https://github.com/ChristopherVR/ooxml/commit/1a4597c5b8c739ba5497b4f421c8811d324b224b))
- **ui:** Offer the shared font catalogue in Visio's font boxes ([e4b729c](https://github.com/ChristopherVR/ooxml/commit/e4b729c91329f000d01241925a9df7d567e5b648))
- **ui:** Keep the Visio zoom slider in Simple view ([0c1137e](https://github.com/ChristopherVR/ooxml/commit/0c1137e723cd244133e2fc66cf86598c043df23b))
- **ui:** Stop Visio's Tell me repeating a command name in its reason ([4086a01](https://github.com/ChristopherVR/ooxml/commit/4086a01f16b63e0b20a3c56eaa659c1d7654f5e6))
- **ui:** Show Visio Shape Data dates as dates ([a445dc2](https://github.com/ChristopherVR/ooxml/commit/a445dc2ed5b9be5518ddc639381f8540f4639a78))
- **ui:** Keep Visio's mini toolbar clear of the shape context menu ([c451405](https://github.com/ChristopherVR/ooxml/commit/c451405e464e6f8368262f5446f8b29ff49f6b88))
- **ui:** Style Visio's Size group and give Size & Position an icon ([f2f7db5](https://github.com/ChristopherVR/ooxml/commit/f2f7db5fffc29b309a59f76780c834dda64ea0f2))
- **ui:** Tidy Visio's ribbon tabs, galleries, colour menus and File rail ([4c249b0](https://github.com/ChristopherVR/ooxml/commit/4c249b0efac31bea23ccfac86fa7baff723d578b))
- **xlsx:** Draw built-in table styles in the grid ([b1d6e72](https://github.com/ChristopherVR/ooxml/commit/b1d6e7223e18c34590cee0f4471dafb30f4dc860))
- **ui:** Keep Excel grid popups in the top layer and inside the window ([d527cf7](https://github.com/ChristopherVR/ooxml/commit/d527cf7b147e39e7f735f9788d407952235b550f))
- **ui:** Return focus from Excel ribbon combo boxes ([5dd11cb](https://github.com/ChristopherVR/ooxml/commit/5dd11cb1986c1c1d54f10e865eb69830b6491733))
- **ui:** Give Excel ribbon commands and folded groups their icons ([87c84e6](https://github.com/ChristopherVR/ooxml/commit/87c84e606842fb7f74809c73f0331534e0c4b991))
- **xlsx:** List only range names in the name box ([2c523f3](https://github.com/ChristopherVR/ooxml/commit/2c523f36da7884e78563d8d2484cc458237cbb4c))
- **xlsx:** Tidy Excel's Scale to Fit, slicer, Format Cells and Tell me ([638ef51](https://github.com/ChristopherVR/ooxml/commit/638ef51fadb4d650a27d0fd37b4d3f54267d3f49))
- **ui:** Give Add Chart Element its own icon and size the backstage name ([0563f65](https://github.com/ChristopherVR/ooxml/commit/0563f657d7b2d89621760f06c721445b5471318c))
- **ui:** Keep menu and ribbon arrow keys from changing the slide ([ebb9cb5](https://github.com/ChristopherVR/ooxml/commit/ebb9cb51580ff72b5a472d33e7787a57891b56c6))
- **ui:** Flip or cap ribbon drop-downs instead of covering the trigger ([b8094cd](https://github.com/ChristopherVR/ooxml/commit/b8094cdffe1873979b9b6c1a5f88ea3ef1b89b56))
- **ui:** Collapse ribbon groups on every PowerPoint tab ([aeef7f9](https://github.com/ChristopherVR/ooxml/commit/aeef7f998ebe4ea4c051a71e3d6b93be0bf42b38))
- **ui:** Close a select list when its pane scrolls the trigger away ([6b67999](https://github.com/ChristopherVR/ooxml/commit/6b67999f4ce5c1ebde11168cb30d92a2ab5fd322))
- **ui:** Open the Transitions and Animations galleries from More ([0504e31](https://github.com/ChristopherVR/ooxml/commit/0504e310fc5b4e0dc1f398089962669594b0d5d1))
- **ui:** Select the slide a thumbnail right-click lands on ([c608e4f](https://github.com/ChristopherVR/ooxml/commit/c608e4f36d0a74606b8a7aee4b7e1e6b517b2330))
- **ui:** Page the PowerPoint tab row when the tabs do not fit ([0315604](https://github.com/ChristopherVR/ooxml/commit/03156047df394ca957533744005f9a16a4874d29))
- **ui:** Type the Tell me ribbon tab map for the pptx project ([1aa945a](https://github.com/ChristopherVR/ooxml/commit/1aa945a6711a164ffd34977ac2776e73f45aff30))
- **pptx:** Import the Slide Sorter zoom slider through ooxml-ui/pptx ([fac12f6](https://github.com/ChristopherVR/ooxml/commit/fac12f64266f82d14bd0f494677cb7205dfe68f7))
- **ui:** Drop two imports the ribbon review left unused ([9231bb2](https://github.com/ChristopherVR/ooxml/commit/9231bb29c20a68c5f88b76321364cd14b91003fa))
- **ui:** Follow word's edge, delete and paste rules for comments ([3337268](https://github.com/ChristopherVR/ooxml/commit/333726856f78220566ce74b0d7b04597c2466376))
- **docx:** Draw smartart on the page and narrow the placeholder note ([4e96505](https://github.com/ChristopherVR/ooxml/commit/4e96505a9ea78c8b05917ce604d3bc03b8cfd1ae))
- **docx:** Apply table style precedence the way Word draws it ([5f9479b](https://github.com/ChristopherVR/ooxml/commit/5f9479b313a4fd5cd90580a135aaaebf22779bee))
- **docx:** Draw paragraph shading and underlines in theme colours ([6211624](https://github.com/ChristopherVR/ooxml/commit/6211624f00cb469b8b13ce00b12d3bff1c33333d))
- **docx:** Resolve outline, shadow, emboss and engrave as Word toggles ([eee140f](https://github.com/ChristopherVR/ooxml/commit/eee140f7be8588aaf66aef66b0679e99abf7dd44))
- **docx:** Draw every list number format as Word 16 does ([f327ac7](https://github.com/ChristopherVR/ooxml/commit/f327ac747dd87087fd03e6b0042e4d4fc0a4a928))
- **docx:** Draw text effects, list number decorations as Word 16 ([280d142](https://github.com/ChristopherVR/ooxml/commit/280d142f10a015df4094b2579a8a23b454158591))
- **docx:** Lay fixed tables out on the grid Word rebuilds from tcW ([ca65f63](https://github.com/ChristopherVR/ooxml/commit/ca65f63ae430aa0ebcd4e50afc10aebbd9bb4bae))
- **docx:** Delete and copy comments with their text in yjs rooms ([810a514](https://github.com/ChristopherVR/ooxml/commit/810a514d63692d7e96f8ce89be855714668ceb94))
- **docx:** Move a bookmark cut with its text to where it is pasted ([4ab490a](https://github.com/ChristopherVR/ooxml/commit/4ab490a1c7e4ba381ecc27b850676d0b47c5d0ae))
- **ui:** Centre Print Layout vertical cell borders on the gridline ([ab57ef0](https://github.com/ChristopherVR/ooxml/commit/ab57ef09c5c451e84894eb5b72f49a67d265006b))
- **ui:** Give the caret back to the equation when Escape closes a gallery ([834b307](https://github.com/ChristopherVR/ooxml/commit/834b307f3dd0b8188f2e5459f9aa5354264b36ce))
- **ui:** Keep word's cell size group on the ribbon at 1280 pixels ([7bbe23c](https://github.com/ChristopherVR/ooxml/commit/7bbe23c7a64d645a3878dea9f93d40d6ceef5a0e))
- **ui:** Insert word's signature line picture without waiting for idle ([9ab047e](https://github.com/ChristopherVR/ooxml/commit/9ab047e0d95483bdca12df7fd9aa73a6fc848110))
- **ui:** Keep Delete working after a ribbon menu pick ([7c0e597](https://github.com/ChristopherVR/ooxml/commit/7c0e597044747b09e272bb9f1a7ef734a4af799c))
- **ui:** Shrink ribbon galleries before folding contextual groups ([17b1218](https://github.com/ChristopherVR/ooxml/commit/17b12184b20107269ffc5c608bd263f364f15070))
- **ui:** Name saved Office files by the content type the save wrote ([fde0bb9](https://github.com/ChristopherVR/ooxml/commit/fde0bb93ee5c2981e517d0d3397e8fa8a0a9d84e))
- **ui:** Keep the message dialog queue in order and moving ([5dfc96f](https://github.com/ChristopherVR/ooxml/commit/5dfc96f426dca7c967f06268fa36c0205ae5959b))
- **ui:** Address the review of the shared VBA elements ([920a639](https://github.com/ChristopherVR/ooxml/commit/920a639739ba927851e3e11b6d1e4448ec8cf467))
- **ui:** Fix composition undo and long-line columns in the code pane ([220453b](https://github.com/ChristopherVR/ooxml/commit/220453bd4e7c51c255e59fb40062b38c66172788))
- **ui:** Give word's table layout ribbon room on wider system fonts ([c4cb386](https://github.com/ChristopherVR/ooxml/commit/c4cb386361e4fc478ff131376e087ef43ae4748d))
- **ui:** Stop copying remote Visio snapshots twice ([46f2f8a](https://github.com/ChristopherVR/ooxml/commit/46f2f8aab8840765c294bfb6ca85b78728ff7887))
- **ui:** Hide gallery tiles a capped ribbon strip clips ([3cbae33](https://github.com/ChristopherVR/ooxml/commit/3cbae33911ddf5f34d0382a2df8c98733d57ba52))
- **ui:** Stack contextual arrange commands three to a column ([a8ded83](https://github.com/ChristopherVR/ooxml/commit/a8ded839cbd267feb5e2db2a4742eb2c9acc1acc))
- **ui:** Fit the whole picture format tab at 1440px ([c26c76c](https://github.com/ChristopherVR/ooxml/commit/c26c76ce1fdbc9c0f137f9e5442157877affe283))
- **ci:** Close the open code scanning alerts and lint for their shapes ([d1c8bef](https://github.com/ChristopherVR/ooxml/commit/d1c8bef90b865324cc97f308b623dfe7addbe3f8))

### Performance

- Optimize XML traversal, startup bundles, and core/UI hot paths ([ea1d4f4](https://github.com/ChristopherVR/ooxml/commit/ea1d4f4cb319ae5383c7957a59437ee890220567))
- Parallelize PPTX load metadata reads and skip Word keystroke page-rect reflows ([40e6bf9](https://github.com/ChristopherVR/ooxml/commit/40e6bf9bbb50c17380e942ae98bf1feccf55e53e))
- **docx:** Parallelize header/footer/note reads and eliminate keystroke DOM scans in HeadingNavigator and PrintEditingIndex ([1d24ccb](https://github.com/ChristopherVR/ooxml/commit/1d24ccb5b3903783a10704b2e005fece1556b618))
- **pptx,diagram,suite:** Memoize chart view-models, fast SmartArt builtin decode, and Suite shell fixes ([e94f701](https://github.com/ChristopherVR/ooxml/commit/e94f7019c62992444cdf6e0fe3e6c2143199d946))
- **xlsx,ui:** Bring pdf-export and controls back within budget ([71ed638](https://github.com/ChristopherVR/ooxml/commit/71ed638554b28aa88699c1846e424d7b3d161b8b))
- **docx:** Load formula table references and number pictures on update ([a1584c1](https://github.com/ChristopherVR/ooxml/commit/a1584c1a46284b089329085069fabd1c22a789e0))

### Refactor

- **ui:** Place Word and Excel popovers with the shared placePopup ([5675b58](https://github.com/ChristopherVR/ooxml/commit/5675b58d5255945d5e1e327399e5ee518128af8a))
- **docx:** Slim the property revision writers and readers ([8ca9fbe](https://github.com/ChristopherVR/ooxml/commit/8ca9fbe177525a70fa91f92c9ac6e596e1346694))
- **docx:** Give bookmarks and comments one edge rule table ([b7ea56f](https://github.com/ChristopherVR/ooxml/commit/b7ea56f7e2e8cfe265b56201c8aaedbc7fc3afd9))
- **ui:** Open the message dialog and message bar to subclasses ([3f7d9aa](https://github.com/ChristopherVR/ooxml/commit/3f7d9aa92b202f1bf8361512da681239c63f084f))

### Documentation

- **docx:** Narrow the picture notices to what remains ([b591af1](https://github.com/ChristopherVR/ooxml/commit/b591af1f2bd6f8bcbe5fa284812441a18b2f38af))

### Testing

- **ui:** Cover the Excel menu scroll, combo focus and current value ([8389d61](https://github.com/ChristopherVR/ooxml/commit/8389d61c0e0294a89d0d6c600f9c9b4837ee883c))
- **ui:** Expect Scale % to wait for Automatic fit in Excel ([3d3ab96](https://github.com/ChristopherVR/ooxml/commit/3d3ab9648cf78975cae18f6acbd253b62690ca9c))

## [2.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.11.0) - 2026-12-05

### Features

- **xlsx:** Add theme effects switching to page layout ([0959883](https://github.com/ChristopherVR/ooxml/commit/0959883fcedd49466291301e09c8665d5e26cfd5))
- **xlsx:** Print rich text runs and header pictures in pdf export ([24d8607](https://github.com/ChristopherVR/ooxml/commit/24d860766b965c616e6e62a3504842afe2e8e0cd))
- **xlsx:** Share filters, views, page setup, protection and pictures ([219c67f](https://github.com/ChristopherVR/ooxml/commit/219c67f8516b82978ef10d1346ed16130da58fea))
- **xlsx:** Edit pivot label, value and top 10 filters and formulas ([f5c3759](https://github.com/ChristopherVR/ooxml/commit/f5c37590ff6567ede277854eef740528ce1e7cfa))
- **ui:** Open excel binary workbooks in the excel editor ([2bccdee](https://github.com/ChristopherVR/ooxml/commit/2bccdee4d72a5a58a86f8558c86e73a1d027416d))
- **xlsx:** Draw shape effects and fills and move form controls ([47ca7dc](https://github.com/ChristopherVR/ooxml/commit/47ca7dccfdef37e3f507b3b96878b68bedcde1b4))
- **xlsx:** Draw activex controls and keep extra sheet views ([e30f90f](https://github.com/ChristopherVR/ooxml/commit/e30f90fa9a163c8daa2cb45801cbafc42abe48c3))

### Bug Fixes

- **xlsx:** List closed features as supported in feature status ([c2139d1](https://github.com/ChristopherVR/ooxml/commit/c2139d15b57d8719198ff91cfcd13ee2d8c4a43c))
- **xlsx:** Stop listing theme effects as missing ([7a4fb18](https://github.com/ChristopherVR/ooxml/commit/7a4fb1876e609cff4e5041a6cc601ac61f19ce9e))
- **xlsx:** Say when a picture inserted while shared stays local ([111af61](https://github.com/ChristopherVR/ooxml/commit/111af610c189aba949f7cc89edf25a1bc580b396))

### Performance

- **xlsx:** Load the writer and snapshot merge on demand ([b86f85a](https://github.com/ChristopherVR/ooxml/commit/b86f85ac3e3b9d4503e1a8ee355343a8c2aab895))

### Documentation

- **xlsx:** Close the pivot filter, formula and shared cache gap ([8437726](https://github.com/ChristopherVR/ooxml/commit/8437726efff0d258f04f501ddbf838f1d3c4624a))

### Testing

- **ui:** Wait for the lazy font request code instead of a fixed delay ([f9d019e](https://github.com/ChristopherVR/ooxml/commit/f9d019ee3bec0fac006f3858f03bf571c791d25f))
- **ui:** Expect the dilated glow filter for word's frosted glass effect ([e98a81c](https://github.com/ChristopherVR/ooxml/commit/e98a81ca6a95e61d5f05d75ba42e1a30827e24af))

## [2.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.10.0) - 2026-12-05

### Features

- **xlsx:** Lay PivotTable value number formats onto the report ([c9a7378](https://github.com/ChristopherVR/ooxml/commit/c9a737868df063d400824f8b6001ca03f7aaf1b9))
- **xlsx:** Keep one zoom per sheet view and save it ([b365bfc](https://github.com/ChristopherVR/ooxml/commit/b365bfcd02997b1d23010a3f298113b0353cc92c))
- **ui:** Copy, cut and paste in Excel Page Layout view ([8eb22d0](https://github.com/ChristopherVR/ooxml/commit/8eb22d0da7736e08ed78fd0ca6b6e20948a76d9b))
- **xlsx:** Add review notes, accessibility pane, proofing and close ([f72a291](https://github.com/ChristopherVR/ooxml/commit/f72a291ff1a161b198492c9a21ca85c07aae60cb))
- **xlsx:** Group any drawings, nested, with Regroup and order ([5f01d65](https://github.com/ChristopherVR/ooxml/commit/5f01d655bc91a0c58736eec95cf262e89d666f81))
- **xlsx:** Add the docked PivotTable Fields pane ([1bf79ef](https://github.com/ChristopherVR/ooxml/commit/1bf79ef38cdc070a64d924b959c116f49e15dd6c))
- **xlsx:** Add @mentions to threaded comments through a host directory ([58e332e](https://github.com/ChristopherVR/ooxml/commit/58e332e02c94ded3b1f2c961800bea9b63a2b2d2))
- **ui:** Open and save OpenDocument spreadsheets in the Excel editor ([3dd5057](https://github.com/ChristopherVR/ooxml/commit/3dd5057116bda9c5f99302656aa3df5991003320))
- **ui:** Add Data > Get Data, Queries & Connections and Edit Links ([cd54834](https://github.com/ChristopherVR/ooxml/commit/cd548341598b77972a2ee9cd4ff3b853edff93b4))

### Bug Fixes

- **docx:** Render embedded pictures inside drawing groups ([7b587f7](https://github.com/ChristopherVR/ooxml/commit/7b587f7c3c09934b8513ab9e4df566a6c19761b0))
- **docx:** Draw underscore glyphs for line tab leaders ([4938409](https://github.com/ChristopherVR/ooxml/commit/4938409f1bc8143e7b179c2a5f9a4f24f0386f52))
- **docx:** Match Word line metrics for legacy East Asian fonts ([cea4c02](https://github.com/ChristopherVR/ooxml/commit/cea4c0251f07c7b0a62bb3d7be8caf260f84332e))
- **docx:** Use Devanagari fallback metrics in browser layout ([dd4a5e4](https://github.com/ChristopherVR/ooxml/commit/dd4a5e4da2abeb31f83b6e56699e620ec098e4fe))
- **docx:** Keep hanging text visible in text box insets ([f621d80](https://github.com/ChristopherVR/ooxml/commit/f621d80fa73aab4a5f4b1e99d3dcd102bcadb72e))
- **ui:** Load Word shaping types for source typechecks ([654c50d](https://github.com/ChristopherVR/ooxml/commit/654c50dbfcba369b95a7cedc8998d40665ce8792))
- **docx:** Reconcile local and upstream Word layout ([bd874f2](https://github.com/ChristopherVR/ooxml/commit/bd874f2cc6504f4197e326c398abcd84f8e85a8b))
- **docx:** Improve Word layout and PDF export fidelity ([36690d4](https://github.com/ChristopherVR/ooxml/commit/36690d450f37538900b179092ee2ca05089b09b3))
- **docx:** Paginate merged floating tables like Word ([03b5fc1](https://github.com/ChristopherVR/ooxml/commit/03b5fc1a107eb223d947c1088a559b720f06396c))
- **docx:** Improve native Word layout and PDF fidelity ([106cd27](https://github.com/ChristopherVR/ooxml/commit/106cd27ed74623b8b4f5a865336e70b60221a37c))
- **docx:** Refresh page references when exporting PDFs ([cbfc44f](https://github.com/ChristopherVR/ooxml/commit/cbfc44f54642df7c1c92c55d4d462ce844da45d4))
- **docx:** Align dot leaders after plain tab stops ([1e5a764](https://github.com/ChristopherVR/ooxml/commit/1e5a76486ca9183e8d1c4993a532b7eef3961941))
- **docx:** Reserve top border space in table rows ([7677c22](https://github.com/ChristopherVR/ooxml/commit/7677c22340bf9b6390e94855b1c30bec66a19770))
- **docx:** Match Word PDF picture rotation and soft masks ([cb911e4](https://github.com/ChristopherVR/ooxml/commit/cb911e469e11e133e344548ffff0d8b5b5e93a92))
- **docx:** Resolve bidirectional paragraph indents ([ca5feb8](https://github.com/ChristopherVR/ooxml/commit/ca5feb8c9d201a1906bcea95b36ef160efe2afb7))
- **docx:** Round scripted font sizes to half points ([d83f06c](https://github.com/ChristopherVR/ooxml/commit/d83f06cb16fb19f32eca797e666aaae81b2ec0a1))
- **pdf:** Export the shared drawing painters and clear lint errors ([e421916](https://github.com/ChristopherVR/ooxml/commit/e4219168d787eea82d94f961b34988c51721b816))
- **docx:** Draw Draft view paragraph border groups as one box ([da95134](https://github.com/ChristopherVR/ooxml/commit/da95134d7cc0296c5bf8e429d56cd75a755190a4))
- **xlsx:** Give back pivot value formats from cells that leave the body ([1774a8f](https://github.com/ChristopherVR/ooxml/commit/1774a8fb2e05bef47a986c3d97330f60202ef02e))
- **xlsx:** Make zoom and view switches non-undoable, like Excel ([add92a0](https://github.com/ChristopherVR/ooxml/commit/add92a00e4c8b9bf6c2c8158585ab91573246455))
- **xlsx:** Address review of notes, accessibility and proofing ([0284b7f](https://github.com/ChristopherVR/ooxml/commit/0284b7f427887f564cf9a95ad594fb44a98765f7))
- **xlsx:** Keep charts out of group changes while shared ([856194a](https://github.com/ChristopherVR/ooxml/commit/856194a6309f76c472da90b4d176bf4b2d30ca5b))
- **xlsx:** Number regrouped groups, pair-check reorder and label group items ([47a037b](https://github.com/ChristopherVR/ooxml/commit/47a037b13e1444574df66b2fa6819a1f1f126f1e))
- **xlsx:** Keep Excel's split order, anchors and prompts for band shifts ([dfb5c13](https://github.com/ChristopherVR/ooxml/commit/dfb5c132e797386f2cfb5468d2169517eba137ee))
- **xlsx:** Rebase multi-range rules, table delete spans, sort bands ([79528b1](https://github.com/ChristopherVR/ooxml/commit/79528b17eac903b1be801f16f3d7f5d30d4b2f8a))
- **xlsx:** Harden the PivotTable Fields pane after review ([2c292d3](https://github.com/ChristopherVR/ooxml/commit/2c292d33682800490f627728e60ded3f75449f48))
- **xlsx:** Harden @mention input, caret handling and searches ([e87fe27](https://github.com/ChristopherVR/ooxml/commit/e87fe277622bf9a16f9c02e56896f8caf825f8d0))
- **ui:** Load the get data error class with the file readers ([1a5689d](https://github.com/ChristopherVR/ooxml/commit/1a5689d5b06e00858bb99a39840096fe30dc5ce7))
- **ui:** Retire media control bars with the stage that holds them ([2ed565a](https://github.com/ChristopherVR/ooxml/commit/2ed565acbfccb311a76a80b9f8f02fc0f1a60762))
- **ui:** Edit a merged excel cell at its top-left anchor ([416719f](https://github.com/ChristopherVR/ooxml/commit/416719f9699ceca72778cc5cc36cf44e2c22b502))
- **docx:** Keep a repeated table header's caret on its first page ([31d2d19](https://github.com/ChristopherVR/ooxml/commit/31d2d1972f274e672a5e14366784346113a9528b))

### Performance

- **teams:** Register only the shared controls the workspace uses ([e6ec77f](https://github.com/ChristopherVR/ooxml/commit/e6ec77f60a20afbe68bbff7c5c50e9ddccf5dfd2))
- **docx:** Check webfonts after a typing pause, not every key ([4e7700b](https://github.com/ChristopherVR/ooxml/commit/4e7700b348871b6993d5ecc804c6b871b4fbab7e))
- **docx:** Redraw only the edited paragraph's decorations ([9bc0b62](https://github.com/ChristopherVR/ooxml/commit/9bc0b62bbb95183c05e62a9c3d5021c6124deebd))
- **pptx:** Select editor chrome state without :has() ([1cb4da7](https://github.com/ChristopherVR/ooxml/commit/1cb4da79d777fbccf53bf69134235724361a3484))
- **ui:** Load the SmartArt engine on first use in Word and Excel ([1c897a9](https://github.com/ChristopherVR/ooxml/commit/1c897a9b43bb063f7ddd1452a7b0aa7627ee8cc2))
- **ui:** Load Word, Visio and Teams dictionaries on first use ([f596a76](https://github.com/ChristopherVR/ooxml/commit/f596a76d61ee61e93b47fe387afb4d82dd9bfe7c))
- **ui:** Read plain workbooks without the Excel format loader ([f9f0df6](https://github.com/ChristopherVR/ooxml/commit/f9f0df67394c938950854af2b9b90afa626e8dc8))
- **ui:** Build the Visio ribbon tabs the first time they show ([10f9952](https://github.com/ChristopherVR/ooxml/commit/10f995200f62fcf89dc5979058fbdcfbec4c163d))
- **docx:** Load the chart engine only for a document with a chart ([a566be2](https://github.com/ChristopherVR/ooxml/commit/a566be2b1e07b958ec4251f16ec780f047a00a8f))
- **ui:** List the suite library from a bytes-free index ([f766486](https://github.com/ChristopherVR/ooxml/commit/f7664868c91c5622907fb9443748b94e695810d5))
- **site:** Load the suite's file browser without the other controls ([01bf9b6](https://github.com/ChristopherVR/ooxml/commit/01bf9b64c62709b8358ac953a9911a7c7cad645d))
- **ui:** Load word's smartart ui on first use and skip it per key ([cc40286](https://github.com/ChristopherVR/ooxml/commit/cc4028690c4dd9b933f811483c490fb7925f18ce))
- **visio:** Load the chart engine only for a drawing with a chart ([965bdd8](https://github.com/ChristopherVR/ooxml/commit/965bdd8d1fc5e11256a93bcf2acca402aff9657a))
- **ui:** Leave the chart format pane out of registerControls ([7a5f593](https://github.com/ChristopherVR/ooxml/commit/7a5f5938a5c1fd7420f09805c90f90cb2ee02630))
- **collab:** Load collaboration only when a document is shared ([a481a18](https://github.com/ChristopherVR/ooxml/commit/a481a18381b6943e1a30a4ea2cd3fc0d09c788a6))
- **ui:** Redraw only replaced paragraphs after word splits and joins ([e29980b](https://github.com/ChristopherVR/ooxml/commit/e29980b2f1cde1278f38b50ed13560f62e60e8cf))
- **ui:** Import word's refresh-time modules once ([da8be93](https://github.com/ChristopherVR/ooxml/commit/da8be9300ccdea15a41e636fd9b411a0ec36a280))
- **ui:** Read only edited paragraphs for word's tab stops ([16f9aff](https://github.com/ChristopherVR/ooxml/commit/16f9affb4b218763c4946a1164b383df1f680746))
- **ui:** Defer word's font check when undoing a split ([bca6f69](https://github.com/ChristopherVR/ooxml/commit/bca6f69db8b6729d95751a2152dcb4f25a990b7f))
- **docx:** Check word's edit guards on changed blocks only ([a85db4d](https://github.com/ChristopherVR/ooxml/commit/a85db4d5cf3a455c523bd599f54e5b597a0b5113))
- **ui:** Build visio ribbon menu items on first open ([85544ab](https://github.com/ChristopherVR/ooxml/commit/85544ab8e0a02ca7efbc513993f216ef00c070ad))
- **xlsx:** Load the chart engine only for a workbook with a chart ([fd9a756](https://github.com/ChristopherVR/ooxml/commit/fd9a756723773295de958a231f6180070b8ccda1))
- **ui:** Load the bundled symbol face when the page first needs it ([8dce106](https://github.com/ChristopherVR/ooxml/commit/8dce106df5bd7529e00423a80a928712a0ef43ba))
- **pptx:** Load the chart engine only for a deck with a chart ([62300b1](https://github.com/ChristopherVR/ooxml/commit/62300b1278a09dd35b1545f26e23d4759c9a38ec))
- **ui:** Load the chart format pane's translations on first use ([5f618b6](https://github.com/ChristopherVR/ooxml/commit/5f618b6058ec3577099b65466c6bb03ccb6ae3fd))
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

- **docx:** Verify Word paragraph marks and formatting ([47a9eb0](https://github.com/ChristopherVR/ooxml/commit/47a9eb09ee99605b50fc91522609069f92ce538e))
- **ui:** Wait for the requested Word view to load ([6a6c50e](https://github.com/ChristopherVR/ooxml/commit/6a6c50e55d99672ea75098cec632400510fec466))
- **visio:** Pin the refusal test's budget to the 100,000-cell floor ([4872e32](https://github.com/ChristopherVR/ooxml/commit/4872e32fb31772adb52a4fd77c73538c797161f5))
- **ui:** Leave no fake indexeddb behind for the next test file ([e3cf3b8](https://github.com/ChristopherVR/ooxml/commit/e3cf3b8c899c3e677a09c5d90c87c0c8a8394dc2))
- **ui:** Keep visio's no-indexeddb store test off a leaked shim ([09b4c96](https://github.com/ChristopherVR/ooxml/commit/09b4c9605517dc130ae67bb159e37a59df8a1118))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 12 updates ([#711](https://github.com/ChristopherVR/ooxml/issues/711)) ([4520757](https://github.com/ChristopherVR/ooxml/commit/4520757d498a68927249e397b3b223c9d49dccc8))

### Chores

- **ui:** Regenerate the custom elements manifest for the account card ([18fa287](https://github.com/ChristopherVR/ooxml/commit/18fa287f18293c07d53f568f1b8fd444be88951b))

## [2.9.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.9.2) - 2026-12-03

### Bug Fixes

- **ui:** Find the print policy anchor in linear time ([c87af3b](https://github.com/ChristopherVR/ooxml/commit/c87af3b44f58436b95930056b2da3941207d8de5))
- **pptx:** Follow category orientation for on-screen value labels ([725a753](https://github.com/ChristopherVR/ooxml/commit/725a75312c5ccf5acecffb5de73b9f5550439e47))

### Testing

- **docx:** Ignore formatting sessions when comparing resolved revisions ([b27713a](https://github.com/ChristopherVR/ooxml/commit/b27713abd0f6c97644d07df4501b298748d3a44a))

## [2.9.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.9.1) - 2026-12-03

### Bug Fixes

- **docx:** Resolve cross-script Word theme fonts ([ce294b4](https://github.com/ChristopherVR/ooxml/commit/ce294b41ed5ab73a700edf36bdc46cbfe4f3e0ed))
- **docx:** Match Word superscript and subscript sizes ([16fd5ac](https://github.com/ChristopherVR/ooxml/commit/16fd5acb1c9ce2c458252aaedf5fb9f5c89e1a3d))
- **docx:** Preserve Unicode and fallback line breaks in PDF ([d7f2192](https://github.com/ChristopherVR/ooxml/commit/d7f2192da4020247c998146ec5164884229df4f2))
- **docx:** Match Word page borders and line numbering ([9721e07](https://github.com/ChristopherVR/ooxml/commit/9721e07b02e760d909b795246a9231d0df62c3d5))
- **docx:** Match Word rotated table-cell pagination ([7d078ad](https://github.com/ChristopherVR/ooxml/commit/7d078ad4cc4d5a3e8cef76ca470b84023bae1b66))
- **docx:** Reserve Word inline drawing effect bounds ([9f1afa7](https://github.com/ChristopherVR/ooxml/commit/9f1afa7b9a0b8aee74e4c6c7be4c7b6e73259594))
- **docx:** Reserve Word binding gutters in page layout ([236d7fa](https://github.com/ChristopherVR/ooxml/commit/236d7fae454e50821845a4728a47375aeff5751c))
- **ui:** Invalidate reused output when source details change ([b8a0ab2](https://github.com/ChristopherVR/ooxml/commit/b8a0ab26f9756cf1512d41a4da5077c22307268d))
- **docx:** Reset print layout when replacing a document ([6bab867](https://github.com/ChristopherVR/ooxml/commit/6bab867071bb45ec75b60665b52c591f0fb3343a))
- **docx:** Keep print pages before the editing overlays ([97ae3aa](https://github.com/ChristopherVR/ooxml/commit/97ae3aaec2bbf9fd34ebde7f09add34ab73977a5))
- **pptx:** Preserve shape geometry and effects in pdf exports ([43ec7a2](https://github.com/ChristopherVR/ooxml/commit/43ec7a210d708714db0eb06dd3121c050b4f903f))
- **pptx:** Match native PDF text layout and symbol bullets ([91bfcc2](https://github.com/ChristopherVR/ooxml/commit/91bfcc2928f53eca5e5597f1103fa19086386dea))
- **pptx:** Keep notes print font and colour inside their CSS value ([15a4199](https://github.com/ChristopherVR/ooxml/commit/15a41995eb40bd1153726ad57f9ed3152f69ad5e))
- **visio:** Print the drawing from a sandboxed frame ([becee36](https://github.com/ChristopherVR/ooxml/commit/becee36ddc37b9c173816631ed74926460c8c6ee))
- **pptx:** Run no script in print windows and refuse odd YouTube ids ([ec45995](https://github.com/ChristopherVR/ooxml/commit/ec45995517047b9edbb11ddf0dfa06a251b25116))
- **ui:** Keep a listed font name to one font-family value ([2b8c8fc](https://github.com/ChristopherVR/ooxml/commit/2b8c8fccdd672ea4eedbc08630b212b3538b83ee))
- **ui:** Quote font names that are not CSS identifiers, add corpus cases ([00d23d5](https://github.com/ChristopherVR/ooxml/commit/00d23d5a085e665f998a0e02ccacdb4c3a3660ec))
- **collab:** Budget awareness by the clock table, report external drops ([8c32642](https://github.com/ChristopherVR/ooxml/commit/8c3264258cf98fb2690939904b64c1d0e25129e8))
- **docx:** Retain run sessions when rejecting formatting ([b1dd03c](https://github.com/ChristopherVR/ooxml/commit/b1dd03c0ff6edcd49d0099d628772d304dc34670))

### Performance

- **ui:** Keep Word print pages mounted across edits ([70cd0b0](https://github.com/ChristopherVR/ooxml/commit/70cd0b0c8c9ff8ad90472ddcac82aae15b4e2167))
- **xlsx:** Keep grid paint lists across pixel scrolls ([804b2b5](https://github.com/ChristopherVR/ooxml/commit/804b2b5c03c9b4b14ee1b98aa4d77a11c0652549))
- **visio:** Reuse a shared worker for consecutive edits ([93214cf](https://github.com/ChristopherVR/ooxml/commit/93214cfd43a65de6f7cb8f4275442feb1de92802))
- **visio:** Retain unchanged page svgs and streamline text ([0f5d1ba](https://github.com/ChristopherVR/ooxml/commit/0f5d1ba7c91c80d9a24bd75a9c4934f07e59f19d))
- **pptx:** Resolve repeated embedded media once per deck ([73e02be](https://github.com/ChristopherVR/ooxml/commit/73e02be8c96e83f43151218ca294496a04782343))
- **pptx:** Reuse shape clips and skip SmartArt layout scans ([c59498c](https://github.com/ChristopherVR/ooxml/commit/c59498cb0ec958de0b19352f7bdced1c301da5a0))
- **pptx:** Start media reads as soon as slides are parsed ([0dc3d50](https://github.com/ChristopherVR/ooxml/commit/0dc3d505612907b79684e2c2be508629888eee82))
- **visio:** Keep editor code out of the parse worker ([34653bb](https://github.com/ChristopherVR/ooxml/commit/34653bbfbe75450a0078b7df25d3848182ac5b1e))

### Testing

- **docx:** Expect Word half-point script sizing in print layout ([4906031](https://github.com/ChristopherVR/ooxml/commit/490603166ec6df3d10e530902685f0a4dfbba370))
- **docx:** Expect Word script sizing in editing view ([16b56fc](https://github.com/ChristopherVR/ooxml/commit/16b56fc55f3cd504219ee348b3806bfefaa2aaa5))
- **docx:** Expect Word insets on transparent outlines ([5fc695d](https://github.com/ChristopherVR/ooxml/commit/5fc695deee8c51b52d49fc3f68ad5effea78e624))
- **docx:** Compare print pages across review modes ([590f7e8](https://github.com/ChristopherVR/ooxml/commit/590f7e8eff31712045799aeca2bbf796883f1d83))

## [2.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.9.0) - 2026-12-02

### Features

- **docx:** Import rtf and opendocument text files ([b0f77b0](https://github.com/ChristopherVR/ooxml/commit/b0f77b07843bd26b1b72757e29b7c1dd801ecc81))
- **docx:** Apply w:dir and w:bdo bidi ordering in layout and PDF ([a96a7ef](https://github.com/ChristopherVR/ooxml/commit/a96a7efaef1c9a47af544263a49929990990d40d))
- **pptx:** Fast file thumbnails from selected slides with a ppi cap ([#537](https://github.com/ChristopherVR/ooxml/issues/537)) ([ebfffd2](https://github.com/ChristopherVR/ooxml/commit/ebfffd2f9cb5e627ffd344de21faf12aba7aa217))

### Bug Fixes

- **pptx:** Paint layout backgrounds in the layout gallery ([#534](https://github.com/ChristopherVR/ooxml/issues/534)) ([a89a3a1](https://github.com/ChristopherVR/ooxml/commit/a89a3a1ce0ac132472e5af8f9b729c4897debf1c))
- **ui:** Decode raster data URLs locally and validate blob URLs ([aca493e](https://github.com/ChristopherVR/ooxml/commit/aca493eb083862a4991ac0f835575f99c7230632))
- **docx:** Keep two page breaks in a row apart ([#540](https://github.com/ChristopherVR/ooxml/issues/540)) ([654ec95](https://github.com/ChristopherVR/ooxml/commit/654ec95e62839d29aa4018347df77b024b0862a7))
- **docx:** Print the editor's pages from the draft view ([#550](https://github.com/ChristopherVR/ooxml/issues/550)) ([5583b14](https://github.com/ChristopherVR/ooxml/commit/5583b14a4d7f6ac3db9034dda3f7c4867e23662d))
- **xlsx:** List every row and value in the autofilter checklist ([#552](https://github.com/ChristopherVR/ooxml/issues/552)) ([92250d7](https://github.com/ChristopherVR/ooxml/commit/92250d77d84ad04caecb5b5fad35740570312c03))
- **xlsx:** Read file-supplied names from own properties only ([#562](https://github.com/ChristopherVR/ooxml/issues/562)) ([8a2dec9](https://github.com/ChristopherVR/ooxml/commit/8a2dec9ef366aece84612d4b7141d2e5b4a70de5))
- Resolve gradient ReDoS, cookie advisory, and CI failures ([b9e8836](https://github.com/ChristopherVR/ooxml/commit/b9e883638f7a5a3e6b6d40596faa79eb31bf9edc))
- **docx,ui:** Preserve grouped text box formatting and vertical anchor in layout and PDF export ([0e24082](https://github.com/ChristopherVR/ooxml/commit/0e2408270ac58dd94b97cdbf18ebc742f32c438e))

### Performance

- **opc,ui:** Wire incremental ZIP saves for Word, PowerPoint and Visio and decouple UI gradient imports ([96c6768](https://github.com/ChristopherVR/ooxml/commit/96c67685dd2561a255baa68797e5a535979eb904))

### Documentation

- Remove obsolete audits and unify guides ([7108708](https://github.com/ChristopherVR/ooxml/commit/7108708fe52d7315a30f72d5c6ea4703becdf389))

### Testing

- **ui:** Drain deferred host-font disconnect in afterEach ([b08bfc3](https://github.com/ChristopherVR/ooxml/commit/b08bfc3d1bc0028a8cd8fde33e3b6819beebec3f))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 12 updates ([65fb26d](https://github.com/ChristopherVR/ooxml/commit/65fb26db5a45a0adb1ebbafe4b1c301b014ac308))
- **deps:** Merge the production dependency updates ([#532](https://github.com/ChristopherVR/ooxml/issues/532)) ([70baded](https://github.com/ChristopherVR/ooxml/commit/70badeda72462d78cea78d17a3b69b5eaf74b45d))

### Chores

- **scripts:** Group flat scripts into subdirectories and remove redundant mobile check ([75d7aea](https://github.com/ChristopherVR/ooxml/commit/75d7aea4c42b344e30b825e1678c7c37ec97e02a))

## [2.8.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.8.1) - 2026-12-01

### Bug Fixes

- **pptx:** Resolve PDF text fields and slide bookmarks ([f7127bc](https://github.com/ChristopherVR/ooxml/commit/f7127bcbf67504851d332ff98dea88956289ee94))
- **pptx:** Start editing inserted text boxes ([1a9aea1](https://github.com/ChristopherVR/ooxml/commit/1a9aea101a7313611ac3a5cfdc515610b70d55d4))
- **pptx:** Preserve standalone text insertion APIs ([8baa4b2](https://github.com/ChristopherVR/ooxml/commit/8baa4b25eb84b147caefd006043e825f0de75bde))
- **pptx:** Share the vector PDF slide renderer across browser and Node ([f5983a5](https://github.com/ChristopherVR/ooxml/commit/f5983a5e7bb9c504d959e6ecc0e40f76b438a44b))
- **pptx:** Improve native PDF text and pie chart fidelity ([21b4e2d](https://github.com/ChristopherVR/ooxml/commit/21b4e2dcdb7b885cc52daf4ca8bf39765babc709))
- **pptx:** Improve native PDF print and link fidelity ([11bb80f](https://github.com/ChristopherVR/ooxml/commit/11bb80f0fcdabb9ac2ad07ce083e07fa34f36ffc))
- **pptx:** Preserve complete browser text link ranges ([fd8f1c7](https://github.com/ChristopherVR/ooxml/commit/fd8f1c77bdfd9c06b0f794d3b8beb6e655f5fcd9))
- **docx:** Render scaled picture shadows ([fe0f91f](https://github.com/ChristopherVR/ooxml/commit/fe0f91f5a631b38430808c77bfc262877c2afbf9))
- **xlsx:** Preserve carried entries and filter recalculation ([cd5f717](https://github.com/ChristopherVR/ooxml/commit/cd5f7177a728b5550e45bb40139d29a87e12dcc1))
- **ui:** Expose load limits in word, excel and visio bindings ([943fdc2](https://github.com/ChristopherVR/ooxml/commit/943fdc2288e6b81dbaab48389fff181ae5b55044))
- **docx:** Stay on the working prosemirror view minor ([33c6388](https://github.com/ChristopherVR/ooxml/commit/33c638856e034f7566216f771b4d795e2e21acf7))

### Testing

- **docx:** Give the drop position stub a neutral affinity ([a3fadd4](https://github.com/ChristopherVR/ooxml/commit/a3fadd4989239f0d89c63cb9c81bae7f5b280e2c))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([dcc51b9](https://github.com/ChristopherVR/ooxml/commit/dcc51b9d240dab88bd7e2ec11d9fc9dd557672eb))
- **deps:** Merge the production dependency updates ([#497](https://github.com/ChristopherVR/ooxml/issues/497)) ([82c164d](https://github.com/ChristopherVR/ooxml/commit/82c164dabe4100afab89c5ca682fe5fbbd3ad0b1))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group across 1 directory with 9 updates ([586e84c](https://github.com/ChristopherVR/ooxml/commit/586e84c43ec60c5c2bc0c35e516dfd8c464e9062))
- **deps-dev:** Merge the development dependency updates ([#498](https://github.com/ChristopherVR/ooxml/issues/498)) ([f0b6ac2](https://github.com/ChristopherVR/ooxml/commit/f0b6ac206bf1f4204f6905b50fc1c4fe09a08abf))
- **deps-dev:** Bump the types group across 1 directory with 2 updates ([88ee234](https://github.com/ChristopherVR/ooxml/commit/88ee2341b052787ce76d6dad83d478c9d32e7f75))
- **deps-dev:** Merge the type definition updates ([#495](https://github.com/ChristopherVR/ooxml/issues/495)) ([7267463](https://github.com/ChristopherVR/ooxml/commit/72674639d16814fc077118506200e3a28a8ac901))

## [2.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.8.0) - 2026-11-30

### Features

- **docx:** Expose the tracked changes display mode ([70ffc85](https://github.com/ChristopherVR/ooxml/commit/70ffc85e7f48283fa6d3907a3f2725a7f27c3347))

### Bug Fixes

- **pptx:** Encode angle brackets in print font styles ([575e2d6](https://github.com/ChristopherVR/ooxml/commit/575e2d6a494e90d2667d071025e3710dc8f1ce60))
- **docx:** Render automatic colours and missing PDF pictures ([31444f8](https://github.com/ChristopherVR/ooxml/commit/31444f83da6e7b85d5b0189d553a437e1ddba8bd))

### Performance

- **pptx:** Speed up deck loading, incremental saving, and slide rendering ([9714b80](https://github.com/ChristopherVR/ooxml/commit/9714b807d107945266abf6dd92687d97d2fac101))
- **xlsx:** Optimize formula recalculation, undo cloning, save/load, layout, and grid rendering ([0e17e2e](https://github.com/ChristopherVR/ooxml/commit/0e17e2e0bf879e210e21225c9767ea21157289ce))
- **visio:** Speed up line-jump routing, ShapeSheet formulas, VSDX editing/parsing, and SVG rendering ([e2af370](https://github.com/ChristopherVR/ooxml/commit/e2af3702bc9b6c46ed747b90ddd421acbb6c957c))
- **docx:** Accelerate load/save, text layout, incremental table pagination, and text measurement ([df816d1](https://github.com/ChristopherVR/ooxml/commit/df816d116bc63b992f51bfafc3a4419c36a72e58))

## [2.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.7.0) - 2026-11-29

### Features

- **pptx:** Embed the symbol fallback face in saved svg files ([75d10bc](https://github.com/ChristopherVR/ooxml/commit/75d10bc411999aca9e48ece26a5597781317805c))

### Bug Fixes

- **visio:** Measure any text in a host FontFace for TEXTWIDTH ([428fa7c](https://github.com/ChristopherVR/ooxml/commit/428fa7c59d4be457bd16185ecb53b35b38b9d392))
- **pptx:** Print symbol-font text with the screen's unicode fallback ([a6000f0](https://github.com/ChristopherVR/ooxml/commit/a6000f0bdc8ce7ec68b53390a95e59ecdd2c00fc))
- **docx:** Place print layout dot leaders on word's page grid ([ccb9335](https://github.com/ChristopherVR/ooxml/commit/ccb93357c4b43855429992741ba5024f997ed2f1))
- **docx:** Draw and measure small caps as word does ([4929238](https://github.com/ChristopherVR/ooxml/commit/4929238645bc8602526722d394dccf3ab8f19670))
- **pptx:** Draw svg export bullets at their own size and colour ([064341d](https://github.com/ChristopherVR/ooxml/commit/064341d627115cdafd6758c4d6f819bac83a94a2))
- **visio:** Measure shaped text and right-to-left paragraphs like visio ([a552139](https://github.com/ChristopherVR/ooxml/commit/a55213950e89b6f07f7cf7e08f4703f577ec6a50))
- **docx:** Grid the tab leaders of turned text boxes on the page ([892a674](https://github.com/ChristopherVR/ooxml/commit/892a674025731cd07df0cc4177e7f788642672fc))
- **pptx:** Draw small caps as powerpoint does ([6fb8268](https://github.com/ChristopherVR/ooxml/commit/6fb8268f7daba6a701f3e80ac96e193d2800fe72))
- **pptx:** Draw small caps in cells, tabs, ruby and editors ([9e49010](https://github.com/ChristopherVR/ooxml/commit/9e4901056ab39d3d9d880744f4d1b00a69e4a018))
- **pptx:** Strike and kern small caps as powerpoint does ([5879ef9](https://github.com/ChristopherVR/ooxml/commit/5879ef9c7bbc35029fb2afee01e4ca9b3f42eeb4))
- **docx:** Turn the text of a rotated text box in the pdf export ([99c97d6](https://github.com/ChristopherVR/ooxml/commit/99c97d63fcbc6987de085d2c5cc412f2f42bc10f))
- **visio:** Draw small caps as visio does, from the style bit ([aa6d46c](https://github.com/ChristopherVR/ooxml/commit/aa6d46c750a52bdec62199a9c3f50d921c85f3d2))
- **docx:** Resolve Word merge and PDF export regressions ([16adbee](https://github.com/ChristopherVR/ooxml/commit/16adbeef6d0ccb08e88802958e8614c7944d5203))
- **docx:** Correct print layout fonts and tracked changes ([c435d25](https://github.com/ChristopherVR/ooxml/commit/c435d254cd858ed2a58fc234889405e6c6918b36))

### Refactor

- **pptx:** Move the built-in table styles into the core ([79b60fb](https://github.com/ChristopherVR/ooxml/commit/79b60fb4f8fa59456c3c8f12f81ac93c43d4ddb4))

### Testing

- **pptx:** Pin the a:buSzPts bullet size to powerpoint 16 ([2d9db27](https://github.com/ChristopherVR/ooxml/commit/2d9db2750b456e57cf9d07d2ae1fa3f344d0a04c))
- **docx:** Pin small caps with horizontal scaling against Word ([f1328f8](https://github.com/ChristopherVR/ooxml/commit/f1328f85b3a67040a0c6159004751386488bb126))
- **docx:** Verify exact drawing geometry across Word views ([3bf01a9](https://github.com/ChristopherVR/ooxml/commit/3bf01a9ac4b79dd0aa4cbe68fe41522c1df9ee09))

## [2.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.6.0) - 2026-11-29

### Features

- **ui:** Take host font files in word, excel, powerpoint and visio ([1f3ded8](https://github.com/ChristopherVR/ooxml/commit/1f3ded8d8b79fa32e306aec477781a0bc99e0253))

### Bug Fixes

- **docx:** Draw print layout text exactly on the layout's baselines ([fb5f8b0](https://github.com/ChristopherVR/ooxml/commit/fb5f8b0a0d330dd25f39e1aea143452d2bd1e18c))
- **docx:** Measure text at a reference size and scale it ([c2b262f](https://github.com/ChristopherVR/ooxml/commit/c2b262f6bcf8fe3eb6652436ac365c871599b75d))
- **docx:** Measure and draw runs without ligatures by default ([61d7fbd](https://github.com/ChristopherVR/ooxml/commit/61d7fbd65c3a3336676d92a763316bb6f61c315f))
- **docx:** Measure editing-view scaled text at the drawn size ([78e0e8f](https://github.com/ChristopherVR/ooxml/commit/78e0e8fd069847052f37235cc12170df8c890d94))
- **ui:** Skip host font families in the webfont lookup at once ([0594306](https://github.com/ChristopherVR/ooxml/commit/05943069cfe77d5d3f330748df3b4e2e5cd01a8b))
- **ui:** Print host FontFace entries in excel and visio ([0abacef](https://github.com/ChristopherVR/ooxml/commit/0abacefc402c67eb371261c11352a56a85c1165a))
- **visio:** Measure TEXTWIDTH in the edit worker with host fonts ([95a902d](https://github.com/ChristopherVR/ooxml/commit/95a902d140e0872ee3be5e250f95e35d832dd21a))
- **pptx:** Redraw the opening preview when the page fonts settle ([087f8e3](https://github.com/ChristopherVR/ooxml/commit/087f8e3f81e66ef6fce649272133f5352259618b))
- **pptx:** Follow host font changes in the wordart outline cache ([5fb5cce](https://github.com/ChristopherVR/ooxml/commit/5fb5cceff4bde811902d63128d536c230578f35b))
- **pptx:** Carry the deck's embedded fonts into vector print ([5aeb438](https://github.com/ChristopherVR/ooxml/commit/5aeb438b9219c9803a9e8d4c32a0a20486bb8763))
- **pptx:** Share host outline files between viewers on one page ([e1d22fa](https://github.com/ChristopherVR/ooxml/commit/e1d22faa990c515f70c183361911cc0eb0fe4e41))

### Documentation

- Say vector print leaves out the symbol fallback font ([d902287](https://github.com/ChristopherVR/ooxml/commit/d9022878254920f882061bed3b19eb8c9a461d89))

## [2.5.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.5.3) - 2026-11-28

### Bug Fixes

- **docx:** Place the line gap above the text in the viewer as word does ([2d6cc15](https://github.com/ChristopherVR/ooxml/commit/2d6cc153a82ddb68787ca2acb8607195e7129695))
- **docx:** Keep the insertion of a deleted paragraph mark ([3ad0ee0](https://github.com/ChristopherVR/ooxml/commit/3ad0ee0b8417f7805dfcc2ee0d9d415768a2d39e))
- **docx:** Show style tab stops in the editor ([6e18711](https://github.com/ChristopherVR/ooxml/commit/6e18711431e2972740fbbb0e51d9c920e0b8e0ad))
- **docx:** Format list numbers with the paragraph mark ([33ba5ab](https://github.com/ChristopherVR/ooxml/commit/33ba5abbd4c5143365a0eceeb1bd28cd54c23f47))
- **docx:** Keep the empty-paragraph size in the editor list marker ([f3c9db3](https://github.com/ChristopherVR/ooxml/commit/f3c9db344c0701640ae50fcb8e4527b701dcb5cc))
- **docx:** Draw compound paragraph borders with word's bands ([77ba712](https://github.com/ChristopherVR/ooxml/commit/77ba7124c933d391bf2e506f7ec9a71a9030062d))
- **docx:** Load fonts embedded in the document in the editor ([f5aebd7](https://github.com/ChristopherVR/ooxml/commit/f5aebd76d22b1ab90bf512dd89791758b7ec380a))
- **docx:** Draw vml horizontal rules and keep their line height ([8a5e372](https://github.com/ChristopherVR/ooxml/commit/8a5e3726ee4b1e33e695f8161055293a259a4a99))

## [2.5.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.5.2) - 2026-11-28

### Bug Fixes

- **docx:** Keep the host focus when a view is set in code ([e5b873b](https://github.com/ChristopherVR/ooxml/commit/e5b873ba4dd2cd3cb641b98004b8d8b237726bc1))
- **docx:** Measure font line heights without whole-pixel rounding ([92348a4](https://github.com/ChristopherVR/ooxml/commit/92348a4dddbb081a3e0f1bda633ec5558a055d94))

## [2.5.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.5.1) - 2026-11-28

### Bug Fixes

- **docx:** Map symbol font list bullets to their glyphs ([18fb1d9](https://github.com/ChristopherVR/ooxml/commit/18fb1d93e7ba6ecb5a1df2656ebe2b6e90d7cf04))
- **docx:** Keep outer content controls the model does not track ([b21c428](https://github.com/ChristopherVR/ooxml/commit/b21c4286a8cab13b44d38abef9d336875f3fde18))
- **docx:** Draw paragraph border shadows and reserve their room ([406b0c1](https://github.com/ChristopherVR/ooxml/commit/406b0c1ca5283f8293f252d79f17c7848fc9a6bb))
- **docx:** Keep the outer content controls of a run through editor edits ([666c0dc](https://github.com/ChristopherVR/ooxml/commit/666c0dcc36a8cff35384e401cc9a6712707ae1b0))
- **docx:** Start the right border shadow at the top only for a group's first paragraph ([c6674df](https://github.com/ChristopherVR/ooxml/commit/c6674df7b0c99b1c886d66743209cbc5399c9011))
- **docx:** Share Word's washout map across the PDF, canvas and Print Layout ([b0698b9](https://github.com/ChristopherVR/ooxml/commit/b0698b9ee8b277553af2abdc25db4ebba9dfd119))
- **docx:** Keep negative indents and share the legacy marker rule ([21ddfe4](https://github.com/ChristopherVR/ooxml/commit/21ddfe4cde9470ce7ba6cce0a8a49acd67c588a1))

### Documentation

- Show the products in use in animated readme pictures ([9e5ec7c](https://github.com/ChristopherVR/ooxml/commit/9e5ec7c78d005042d2c3c23f24cccb912d036e3b))

## [2.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.5.0) - 2026-11-27

<!-- release-notes: 2.5 -->

This release brings the Word, Excel, PowerPoint and Visio ribbons closer to Microsoft 365. Word gains the Mailings, Design, References, Draw and Equation tabs, Read Mode, Outline, Web Layout and Focus, Quick Parts, Signature Line and Sign, Online Video and the Table Design and Layout tabs; Excel the PivotTable, Chart Format, Picture Format, Shape Format and Draw tabs and Place in Cell; PowerPoint ink tools, the Animation Painter and the Video, Audio, Playback and SmartArt Format tabs; and Visio stencil menus and Open Object for embedded files. One Office Add-ins dialog serves every editor: installs need consent, task panes run only when the host turns the runtime on, and the Store stays hidden until the host links a marketplace. A shared ink canvas, pen strip and Ruler serve the three Draw tabs, and one `setInkMathRecognizer` serves Ink to Math everywhere. Optional tools load on first use, and every new service (signing, video search, shared building blocks, handwriting recognition) is off until the host supplies it. Version 2.2.0 was prepared on 2026-11-26 but never published; its changes are part of this release. Upgrade together with the packages under "Released together"; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md) gives the before and after for each change below.

**[Introducing OOXML 2.5](https://christophervr.github.io/ooxml/releases/2.5/)** tells the story of this release. Every change to the shared UI is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.5/#changes-ui-mcp) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5.md#changes-ui-mcp)).

### Behaviour changes

- **Word view modes:** `viewMode` in `getNavigationProps()` and the `onViewModeChange` callback carry `DocumentView`, one of six views, instead of `'draft' | 'print'`; `DOCUMENT_VIEWS` and `isDocumentView` are exported from `ooxml-ui/docx` ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#word-view-modes-have-six-values)).
- **Add-ins Store:** hidden until `setOfficeAddInStorefront` enables it, so Get Add-ins opens on My Add-ins; task panes run only after `setOfficeAddInRuntime` ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#the-add-ins-store-is-off-until-the-host-enables-it)).
- **Ribbon layouts:** PowerPoint Home's Arrange moved into Drawing and its Comments group to the header button, Excel's Insert, PivotTable and Sparkline commands and Word's Insert order follow Microsoft 365, and Word and Excel show a Draw tab; every 2.1 ribbon ID still hides what it hid ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#ribbon-layouts-follow-microsoft-365)).
- **Signed documents:** a document with a valid signature opens read-only with an Edit Anyway bar ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#new-host-services-are-off-until-you-supply-them)).
- **On-demand code:** more of each editor loads from your origin on first use, so deploy every file of `dist` ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#more-code-loads-on-first-use)).
- **Dependencies:** `emf-converter` is pinned to 5.0.1 ([guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#upgrade-the-packages-together)).

### Added

- **Shared:** the Office Add-ins dialog and its settings (`setOfficeAddInCatalog`, `setOfficeAddInStorefront`, `setOfficeAddInPreferences`, `setOfficeAddInMarketplaceResolver`, `setOfficeAddInRuntime`) with the pane client `connectOfficeAddIn`; the `office-ui-ink-canvas` and `office-ui-ink-pens` elements, Ink Replay and the Ink Equation dialog behind `setInkMathRecognizer`.
- **Word:** the editor properties and binding props `mailMergeDataSource`, `emailProvider`, `onlineVideoHosts`, `onlineVideoSearch` (with `createYouTubeVideoSearch`), `buildingBlocksStore` (with `createBuildingBlocksStore` in `ooxml-ui/suite`) and `documentSigner`; `exportDocxPdf` now wraps `ooxml-core/docx/pdf-export`.
- **Excel:** the `imageProvider` property and binding prop.
- **PowerPoint:** `configurePptxDraw`, the docked Comments pane, Picture Layout and the progressive deck rules controller.
- **Visio:** the stencil menus and dialogs, Edit Master, picture insertion for SVG, BMP, TIFF and EMF, and the `openEmbeddedDocument` file command.

### Fixed

- **Focus and keyboard:** dialogs return focus to their openers across shadow roots, ribbon focus survives a group folding, folded groups restore from left to right with captions broken between words, and disabled commands expose their reason to assistive technology.

### Released together

- [`ooxml-core` 2.5.0](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md): the models, layout, writers and add-in validation these editors run on.
- [`ooxml-mcp` 2.0.1](https://github.com/ChristopherVR/ooxml/blob/main/mcp/CHANGELOG.md): the combined MCP server, with its rewritten README.
- [Word packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/CHANGELOG.md): the six `docx-*-viewer` bindings 2.1.0, which mount `<docx-editor>`, `docx-core` 2.0.1 and `docx-viewer-mcp` 2.0.1.
- [Excel packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/CHANGELOG.md): the six Excel bindings 2.1.0, which mount `<xlsx-editor>`, `@christophervr/xlsx-core` 2.0.1 and `xlsx-viewer-mcp` 2.0.1.
- [PowerPoint packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/CHANGELOG.md): the React, Vue, Angular and Svelte viewers 5.2.0, `pptx-vanilla-viewer` 4.2.0, `pptx-viewer-core` 5.0.1, `pptx-viewer-mcp` 3.0.1 and `@christophervr/pptx-viewer` 3.0.1, all on `ooxml-ui/pptx`.
- [Visio packages 2.0.1](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/CHANGELOG.md): `visio-core`, the six `visio-*-viewer` bindings on `ooxml-ui/visio`, and `visio-viewer-mcp`.
- [OpenTeams packages 2.0.1](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/CHANGELOG.md): the six `openteams-*-viewer` bindings, which mount `<teams-app>` from `ooxml-ui/teams`, and `openteams-server`.

## [2.1.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.1.2) - 2026-11-25

## [2.1.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.1.1) - 2026-11-25

### Bug Fixes

- **docx:** Match Word paragraph and page story layout ([8873a17](https://github.com/ChristopherVR/ooxml/commit/8873a17629ee89d792b7ae074b2394a7fe6bbfd4))

## [2.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.1.0) - 2026-11-25

### Features

- **ui:** Add Office icon, symbol, WordArt and Zoom commands ([f122688](https://github.com/ChristopherVR/ooxml/commit/f1226885ee2c9ad3b9baee408a3fc91ddf2705a2))
- **office:** Extend icon, symbol, WordArt and Zoom workflows ([6668363](https://github.com/ChristopherVR/ooxml/commit/66683637681d54f4980e76fc37372cd8d4dc7bac))
- **pptx:** Add screen capture, photo albums and slide reuse ([c05b53d](https://github.com/ChristopherVR/ooxml/commit/c05b53d266912988b1494f6ab2916c8fd84b1b5b))
- **pptx:** Refresh saved Zoom previews and edit covers ([719a7bb](https://github.com/ChristopherVR/ooxml/commit/719a7bbd87db66e62c0d16063c79b771fda979ed))
- **office:** Close recording, zoom, and graphics editing gaps ([823fdfb](https://github.com/ChristopherVR/ooxml/commit/823fdfb307cbb06abfddfd63924fdce3bbdcae71))
- **pptx:** Add a floating screen recording dock ([994f3a4](https://github.com/ChristopherVR/ooxml/commit/994f3a4f5054431e7a44fdb4af66b76988667b9c))
- **ui:** Share local 3d and object insertion across editors ([73c7c38](https://github.com/ChristopherVR/ooxml/commit/73c7c3829be15a0cbf47070228c143fee94cce11))
- **docx:** Insert local 3d models and office objects ([8f6228d](https://github.com/ChristopherVR/ooxml/commit/8f6228d00d4c58b5e3cf7f68591202693f051224))
- **xlsx:** Insert local 3d models and embedded office files ([f6d4ab3](https://github.com/ChristopherVR/ooxml/commit/f6d4ab3cc51680688a314de7785ac030981b211f))
- **office:** Add cameo, forms, and add-in commands ([8398d42](https://github.com/ChristopherVR/ooxml/commit/8398d423d317397d3fe1f796315d284cd0cfa050))
- **xlsx:** Trace OFFSET/INDIRECT, add two-digit-year and list-validation error rules, step chosen branches ([3592ca7](https://github.com/ChristopherVR/ooxml/commit/3592ca7a99f349a49b60f97cb832ef2678cff375))
- **xlsx:** Support changing workbook themes, colors, and fonts ([5b22209](https://github.com/ChristopherVR/ooxml/commit/5b2220978086dde3edb3ffa3a6d5c2afc91246de))
- **pptx:** Demote/promote bulleted paragraphs on Tab/Shift+Tab ([bf68c12](https://github.com/ChristopherVR/ooxml/commit/bf68c12efd29d822f8ebd0961126cc83ef1edc1a))
- **pptx:** Enable SmartArt Design commands across all five bindings ([a5e4b8f](https://github.com/ChristopherVR/ooxml/commit/a5e4b8f9d4ce259c566caaf9ff1a53d330996f37))
- **visio:** Support ChartEx embedded chart reading, rendering and insertion ([1a721c8](https://github.com/ChristopherVR/ooxml/commit/1a721c86b013a7dfb287a225e4c7cc5dff9accb1))
- **pptx:** Wire collapsed search box and ribbon display options parity ([9612487](https://github.com/ChristopherVR/ooxml/commit/9612487593853b3ed4d3b2fa40a8dafceef57806))
- **xlsx:** Wire Flash Fill, Subtotal, Consolidate and Advanced Filter UI ([da14ffe](https://github.com/ChristopherVR/ooxml/commit/da14ffe7c70179f03c6d05c684865f378590ebf5))
- **docx:** Save Word documents as real vector PDFs ([d594dc6](https://github.com/ChristopherVR/ooxml/commit/d594dc6a72e9fe0dabc23299a37a0c37ea7b2ffd))
- **docx:** Open PDFs as editable documents ([5fbf424](https://github.com/ChristopherVR/ooxml/commit/5fbf4245775092dc176babcaad71da3b8db8664e))
- **ui:** Add links, outlines, tags and PDF/A to the vector PDF writer ([19a68b8](https://github.com/ChristopherVR/ooxml/commit/19a68b8ec2e048162993dffb34c6c8fe20f58b72))
- **docx:** Add links, bookmarks, tags, PDF/A and markup to PDF export ([c7b577d](https://github.com/ChristopherVR/ooxml/commit/c7b577ddad5962a32e458d735c23d7e6657df3a4))
- **docx:** Export charts, shapes, text boxes and page marks to PDF ([34804a9](https://github.com/ChristopherVR/ooxml/commit/34804a9110a2df04edc8bfbf8531bbbde457d23d))
- **docx:** Add a light pdf-convert entry for the editor ([84a58d4](https://github.com/ChristopherVR/ooxml/commit/84a58d4fe9ec2c9b304ae094538e2c2df03febe0))
- **docx:** Close the remaining Save as PDF gaps ([73618be](https://github.com/ChristopherVR/ooxml/commit/73618bec44cc143552e02ab72ba701b97d6f58bb))
- **xlsx:** Close AutoFilter remainders (table headers, date tree, CF colors and icons) ([cdd2be9](https://github.com/ChristopherVR/ooxml/commit/cdd2be9cdbf7333eae83161cda67ce1720b52409))
- **docx:** Add AutoCorrect and AutoFormat as you type ([336774b](https://github.com/ChristopherVR/ooxml/commit/336774b084d4b173bfbc54f6be00312e1f5f6f9b))
- **docx:** Close remaining Save as PDF gaps (watermarks, shadows, WordArt, lists, balloons, PDF/A-2a, PDF/UA) ([31ff2d1](https://github.com/ChristopherVR/ooxml/commit/31ff2d1f222e5f8a66a52e89c208d567932a7296))
- **docx:** Close remaining PDF import gaps (gradients, patterns, clips, shape text, wpg groups, section endnotes, split rows, ICC, JBIG2 ext) ([4a31b5c](https://github.com/ChristopherVR/ooxml/commit/4a31b5c5416277b1f309964e88fb435b2810a85c))

### Bug Fixes

- **security:** Address open CodeQL findings ([d3cfa23](https://github.com/ChristopherVR/ooxml/commit/d3cfa23a430dad131e7a62a5b6db929b7082ce49))
- **ci:** Preserve Office ribbon and section contracts ([db09977](https://github.com/ChristopherVR/ooxml/commit/db09977aa79fb5fc306c52907977ea30481e157c))
- **ui:** Restore mobile Office ribbon actions ([a3a4e67](https://github.com/ChristopherVR/ooxml/commit/a3a4e679892608f65ea7fe2957be9d94a28d44db))
- **pptx:** Use the shared element base for Zoom cover controls ([0e8b065](https://github.com/ChristopherVR/ooxml/commit/0e8b065dc0debdd038acf00d3551bef11d320f94))
- **security:** Harden inline SVG previews ([a2041da](https://github.com/ChristopherVR/ooxml/commit/a2041dabc71fa57805d9d8e2d7ea772c648a0d51))
- **pptx:** Show pinned recording controls in contrast themes ([bd4331a](https://github.com/ChristopherVR/ooxml/commit/bd4331af6f7eb872a9d4099ef00b886dc28f6335))
- **office:** Restore parity builds and editor startup ([7c63d22](https://github.com/ChristopherVR/ooxml/commit/7c63d229692d9e4565adaafecd46d298900a9c2d))
- **pptx:** Keep Forms actions and preview replay reachable ([40bf470](https://github.com/ChristopherVR/ooxml/commit/40bf470cc88309362a77f910a92149f13c60b58a))
- **pptx:** Preserve Forms during React updates ([28e2f2b](https://github.com/ChristopherVR/ooxml/commit/28e2f2b8190bc0b4c4ad37d8f65ed594381053a8))
- **pptx:** Localize empty decks for regional locales ([41e4404](https://github.com/ChristopherVR/ooxml/commit/41e44048e15c2117494b2c4c16b1446c7b63cd58))
- **pptx:** Fix table cell bold:false paint, font buttons, and Esc selection ([9c2763d](https://github.com/ChristopherVR/ooxml/commit/9c2763d35ddcd008a2251768bf98f22e9e931a5f))
- **pptx:** Keep non-bold cell weight inheritance and remove elementId check on TableCellEditorState ([0d5f08b](https://github.com/ChristopherVR/ooxml/commit/0d5f08b32f0a51e913c28783cffe786bf65c1288))
- **docx:** Draw header and footer tables with their borders ([48fc436](https://github.com/ChristopherVR/ooxml/commit/48fc43622e5a5b892da98730330183dd8ca11466))
- **docx:** Keep Draft view tables inside the paper ([3cd001b](https://github.com/ChristopherVR/ooxml/commit/3cd001bf773d9deac69c7cd636fdae14cc78a55e))
- **docx:** Lay Draft view table columns out from the grid ([5ba38f4](https://github.com/ChristopherVR/ooxml/commit/5ba38f4ba19b869cd4292654d74320ed401ef501))
- **pptx:** Dismiss previous PDF approximation notice on clean export ([fdee453](https://github.com/ChristopherVR/ooxml/commit/fdee453b42708b69258f4fe694c642e24e89e713))
- **ci:** Fix docx equation double-click, svelte binding check, and perf budgets ([fba38d6](https://github.com/ChristopherVR/ooxml/commit/fba38d690675f25a9038aa3a46d55b5b4cfa9c43))
- **docx:** Split oversized cantSplit rows by default with configurable Word clipping ([#323](https://github.com/ChristopherVR/ooxml/issues/323)) ([7b7890f](https://github.com/ChristopherVR/ooxml/commit/7b7890f88da1e080a52a70f302bd5def9773c92f))

### Testing

- **docx:** Add table report fixtures checked against Word ([0574d61](https://github.com/ChristopherVR/ooxml/commit/0574d6102a85b8dec34baf8b1ab20154770f4848))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 6 updates ([#306](https://github.com/ChristopherVR/ooxml/issues/306)) ([9d239b5](https://github.com/ChristopherVR/ooxml/commit/9d239b52371093145a6a3bef5c234e871c6ba473))
- **deps:** Bump the production-minor-and-patch group with 19 updates ([8b8f178](https://github.com/ChristopherVR/ooxml/commit/8b8f1780e565ac02151ddad4f58e3c74903ab2f8))
- **deps:** Update compatible production dependencies ([69e7fba](https://github.com/ChristopherVR/ooxml/commit/69e7fba6a231e6b0461ed91840582667ae3d6012))
- **deps:** Apply compatible updates from PRs #326 and #327 ([6130d6a](https://github.com/ChristopherVR/ooxml/commit/6130d6afc55d3f459423042525d735f5d48a2501))
- **deps:** Bump the production-minor-and-patch group across 1 directory with 3 updates ([#328](https://github.com/ChristopherVR/ooxml/issues/328)) ([38becc0](https://github.com/ChristopherVR/ooxml/commit/38becc0cdb61a88f8282f14617a1778f4ffaef5b))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 5 updates ([1de2f58](https://github.com/ChristopherVR/ooxml/commit/1de2f5802035cecc41059252691efc14fc6d2951))
- **deps-dev:** Reconcile development dependency updates ([1b1f293](https://github.com/ChristopherVR/ooxml/commit/1b1f29363b97bb4ac83728892938829dedd0a0b0))
- **ci:** Apply the latest Office browser repairs ([be63008](https://github.com/ChristopherVR/ooxml/commit/be63008d57e4d0a966e6c0fcb6fc15d6e59dff28))
- **ci:** Apply the latest Office browser repairs ([e202e5f](https://github.com/ChristopherVR/ooxml/commit/e202e5fd7c74a296b83c74c0f1780f5e418c736f))
- **ci:** Apply the latest Office browser repairs ([cb7635a](https://github.com/ChristopherVR/ooxml/commit/cb7635ab113541b0f054990888f63fed0117a5be))
- **ci:** Incorporate verified PowerPoint and parity updates ([008ece4](https://github.com/ChristopherVR/ooxml/commit/008ece4a3d696bbad0e9266f38eb2d3737a954d8))
- **ci:** Incorporate verified PowerPoint and parity updates ([bc50118](https://github.com/ChristopherVR/ooxml/commit/bc5011889ea0f1f42493d733bceda72b2b576f70))
- **ci:** Incorporate verified PowerPoint and parity updates ([b50553d](https://github.com/ChristopherVR/ooxml/commit/b50553d719635921c206d240de37f7c0269dc1df))
- **ci:** Integrate Office fixes and dependency updates ([3d436e0](https://github.com/ChristopherVR/ooxml/commit/3d436e0c7505cee722dafa343e5c6c2b290e5e24))
- **ui:** Update custom-elements.json for searchExpanded ([117558a](https://github.com/ChristopherVR/ooxml/commit/117558acde4728c233b2ca5f193e7f81e8b70fc0))

## [2.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@2.0.0) - 2026-11-21

<!-- release-notes: 2.0 -->

This release makes the shared elements and the Word, Excel, PowerPoint, Visio and Teams editors behave like Office for keyboard and screen-reader users and safe in front of untrusted documents and peers. F6 moves between the regions of every editor, dialogs keep focus and give it back, controls meet contrast and target-size rules, and every change is checked in a real browser before release. The editors show whether a signature actually verifies, PowerPoint waits for Enable Content before it fetches linked pictures and media, Excel calculates slow workbooks off the page, and an editor removed from the page frees its memory. Theme tokens now resolve where they are read, so a container-level override reaches every control inside it. Upgrade together with the packages under "Released together"; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md) shows the before and after for every breaking change.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to the shared UI and MCP packages is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-ui-mcp) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-ui-mcp)).

### Released together

- [`ooxml-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md): the models, verified signatures, limits and collaboration checks these elements show.
- [`ooxml-mcp` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/mcp/CHANGELOG.md): the combined MCP server whose tools the PowerPoint assistant runs on the open deck.
- [Word packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/CHANGELOG.md): the six `docx-*-viewer` bindings of `ooxml-ui/docx`.
- [Excel packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/xlsx/CHANGELOG.md): the six Excel bindings of `ooxml-ui/xlsx`.
- [PowerPoint packages](https://github.com/ChristopherVR/ooxml/blob/main/viewers/pptx/CHANGELOG.md): the React, Vue, Angular and Svelte viewers 5.0.0 and `pptx-vanilla-viewer` 4.0.0, built on `ooxml-ui/pptx`.
- [Visio packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/CHANGELOG.md): the six `visio-*-viewer` bindings of `ooxml-ui/visio`.
- [OpenTeams packages 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/CHANGELOG.md): the six `openteams-*-viewer` bindings of `ooxml-ui/teams` and `openteams-server`.

## [1.54.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.54.3) - 2026-11-18

### Bug Fixes

- **xlsx:** Show the correct icons in the Borders menu ([23f4f70](https://github.com/ChristopherVR/ooxml/commit/23f4f705c859b14cef31e515c893396af67a7886))

## [1.54.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.54.2) - 2026-11-17

### Bug Fixes

- **ui:** Paint symbol-font bullets and text where the font is missing ([daa0cbe](https://github.com/ChristopherVR/ooxml/commit/daa0cbe4bce001e19137831fc55784e8e7836412))
- **ui:** Remap symbol-font text inherited from the body and in tab runs ([e89c9da](https://github.com/ChristopherVR/ooxml/commit/e89c9dae9332efb6ad40b1ba93c913454c32f8ad))
- **pptx:** Bundle an offline fallback for missing symbol glyphs ([a92d15f](https://github.com/ChristopherVR/ooxml/commit/a92d15f3ac0cad34125147b97101ea64d1e658a3))
- **pptx:** Preserve Unicode symbol bullets ([ecf4dab](https://github.com/ChristopherVR/ooxml/commit/ecf4dab63a96f8a16da15c59d557d284b9002d78))

## [1.54.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.54.1) - 2026-11-17

### Bug Fixes

- **pptx:** Preserve filtered combo chart series ([2b6fce9](https://github.com/ChristopherVR/ooxml/commit/2b6fce99f8d317e9302c86a965c376827593080f))
- **pptx:** No compatibility notice for hidden OLE frames and VML choices ([#301](https://github.com/ChristopherVR/ooxml/issues/301)) ([8449e8b](https://github.com/ChristopherVR/ooxml/commit/8449e8b20046941494f7650a0574bf45674ba15f))

### Testing

- **ui:** Keep animation frames alive after a test fakes the timers ([53ccd97](https://github.com/ChristopherVR/ooxml/commit/53ccd976a5de222c91875ac9ff35d17b9da632d1))

## [1.54.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.54.0) - 2026-11-16

### Features

- **diagram:** Name the smartart galleries in every locale ([d753545](https://github.com/ChristopherVR/ooxml/commit/d753545c195d57a0a50110f9928d4f40a412ef93))
- **ui:** Draw smartart 3d and scene cameras approximately in svg ([52565c8](https://github.com/ChristopherVR/ooxml/commit/52565c8c66f67fd089c2d819094d4fcb78a29d43))
- **pptx:** Preview a 3-d smartart style pick in the editor ([f6a49c7](https://github.com/ChristopherVR/ooxml/commit/f6a49c7d025319f8c77af5bc945859e6c6cceb18))
- **ui:** Offer picture fills in the shared chart Format pane ([73c1540](https://github.com/ChristopherVR/ooxml/commit/73c15404aa990fb0ab4f63ad82931d0ff306e40f))
- **docx:** Read, paint and save chart picture fills ([f61b254](https://github.com/ChristopherVR/ooxml/commit/f61b254dedbe0c24b2dec435e2cbcc3bdcc780b7))
- **xlsx:** Paint and save chart picture fills ([1ab86c5](https://github.com/ChristopherVR/ooxml/commit/1ab86c50821dc191bd76f2e70910218fef1aa634))
- **visio:** Offer picture fills in Format Chart ([b61636a](https://github.com/ChristopherVR/ooxml/commit/b61636af9f25d4f37e7da1ccd29b6f4837671107))
- **pptx:** Edit error bars in the chart Format pane ([9dddc65](https://github.com/ChristopherVR/ooxml/commit/9dddc65d545db3aa8dd37481dabd010fb59a3644))
- **pptx:** Edit trendlines in the chart Format pane ([1a10b04](https://github.com/ChristopherVR/ooxml/commit/1a10b048cc53a0d412d3fb110cdf53bbd6bf9c44))
- **chart:** Insert pareto, map and every chartex family in office hosts ([b7c5c20](https://github.com/ChristopherVR/ooxml/commit/b7c5c2050830092620b01fc2fe58d895024a0693))
- **chart:** Author chartex axes, series names, bins and map options ([ae90807](https://github.com/ChristopherVR/ooxml/commit/ae9080702e26cd5e291068fb46c895790d45b888))
- **pptx:** Resolve inspector field choices and bounds from the target ([4e7a89e](https://github.com/ChristopherVR/ooxml/commit/4e7a89eb756036483201e19a6ed2525fa812039f))
- **pptx:** Draw the artistic effect gallery from a shared descriptor ([ed32afa](https://github.com/ChristopherVR/ooxml/commit/ed32afa173e2464c42daf6a6a6a1a36c94b3fbd8))
- **ui:** Add the shared slide sorter controller ([2c7ea37](https://github.com/ChristopherVR/ooxml/commit/2c7ea37fa752478c9e559172139de0b3d0e1b529))
- **ui:** Add the shared outline view edit session ([f9ccda4](https://github.com/ChristopherVR/ooxml/commit/f9ccda429d01a8cf355501cc6061ebc1027dd409))
- **ui:** Add the shared comments panel controller ([31025c6](https://github.com/ChristopherVR/ooxml/commit/31025c61f9e50ac46b9367c15c2edf2aea35a28f))
- **ui:** Add the shared selection pane controller and row labels ([b95aac0](https://github.com/ChristopherVR/ooxml/commit/b95aac05ae957c1cbb0ceb93a9d8d8b27acd3998))
- **ui:** Add the shared find and replace bar controller ([04d02e9](https://github.com/ChristopherVR/ooxml/commit/04d02e9cc0e97d2ad79f99e8a1dfe59c1b04ce46))
- **ui:** Add the shared slide rail controller ([854bf8a](https://github.com/ChristopherVR/ooxml/commit/854bf8a9d69428445075e5bb4118b45e51bec5d7))

### Bug Fixes

- **diagram:** Translate the smartart 3d render notes in every locale ([a5f30d3](https://github.com/ChristopherVR/ooxml/commit/a5f30d3ab5686615a8e03a4823c291346125f2e8))
- **pptx:** Draw a slide background fill on the canvas at once ([de43928](https://github.com/ChristopherVR/ooxml/commit/de439289743cd4f1ab31a198d0555b0f5677cf33))
- **pptx:** Enable Erase All Ink on Slide only for the slide's own ink ([c228dc4](https://github.com/ChristopherVR/ooxml/commit/c228dc4f20f267955feb707330128bb4686ab0e2))

### Refactor

- **pptx:** Read colour opacity through the shared resolver alpha ([364931a](https://github.com/ChristopherVR/ooxml/commit/364931adfa14f8a9bb570effbc75811b37354578))
- **pptx:** Draw alt text and picture fields from shared descriptors ([284911c](https://github.com/ChristopherVR/ooxml/commit/284911cf480d5754b9c7fc5ac4e9fe39a72e26c3))
- **pptx:** Draw paragraph and character spacing from shared descriptors ([f22ec0b](https://github.com/ChristopherVR/ooxml/commit/f22ec0bd170dc8a28b7cb64463387b828fae42c4))
- **pptx:** Draw the table options from shared descriptors ([653aa51](https://github.com/ChristopherVR/ooxml/commit/653aa512e6f73649dcbd8fe6bf47b37fc3585a96))
- **pptx:** Draw the picture colour effects from shared descriptors ([8057444](https://github.com/ChristopherVR/ooxml/commit/805744474f36c528717fa698dbb5ae4b2ae30c48))
- **pptx:** Draw the slide Background card fields from shared descriptors ([1106901](https://github.com/ChristopherVR/ooxml/commit/11069016062cb496d8a4a700ba377cb953c6f035))
- **pptx:** Draw the media playback options from shared descriptors ([2ba4d6f](https://github.com/ChristopherVR/ooxml/commit/2ba4d6f1800cc56dfeee2c287088f22762ea5885))
- **pptx:** Draw the OLE object card from shared descriptors ([771c5d6](https://github.com/ChristopherVR/ooxml/commit/771c5d6a296cbb55bb4d6b375243c493c9235307))
- **pptx:** Draw Action Settings from shared descriptors ([2e72f5e](https://github.com/ChristopherVR/ooxml/commit/2e72f5e297800f5b41262f17f7a653d3d12007eb))
- **pptx:** Draw the media trim fields from shared descriptors ([bfa0cf7](https://github.com/ChristopherVR/ooxml/commit/bfa0cf719061e34aeb05bad0d813b662b8eefdc8))
- **pptx:** Draw the table cell formatting from shared descriptors ([fd88bcd](https://github.com/ChristopherVR/ooxml/commit/fd88bcda532dd514b87b343f5bdb7fed1a822bd6))
- **ui:** Share the zoom to selection computation ([9b5912f](https://github.com/ChristopherVR/ooxml/commit/9b5912fd9d67daf49a214120f1811ad4f08081d9))

### Testing

- **docx:** Record the new chartex and units exports in the public surface ([cd4a970](https://github.com/ChristopherVR/ooxml/commit/cd4a9702d2cdcb56a0b5bbf14f38d1db7d18d7a7))
- **xlsx:** Wait for the grid to reposition after a split switch ([46a72ea](https://github.com/ChristopherVR/ooxml/commit/46a72eae820e3698636cfb65506c7cc235dacdbc))
- **ui:** Pin the split switch viewport and remove leaked scrollHeight stubs ([068bbca](https://github.com/ChristopherVR/ooxml/commit/068bbca400f827103e4a262c4b6a1ee444dc3c14))

### Dependencies

- **deps:** Take the open dependency updates in one change ([8eab074](https://github.com/ChristopherVR/ooxml/commit/8eab0749af462b944cda96a92e723132e9031f7a))
- **deps:** Keep jsdom on 30 until the tests follow its css output ([f35ce9c](https://github.com/ChristopherVR/ooxml/commit/f35ce9c3a156d72e21abe24dce384f379af27a5a))
- **deps:** Update jsdom to 31 and read styles the engine's way in tests ([953f0e4](https://github.com/ChristopherVR/ooxml/commit/953f0e4a5e9a8d152edd3ea2169088f3248574a6))

## [1.53.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.53.0) - 2026-11-16

### Features

- **ui:** Offer the full built-in smartart catalogue in every gallery ([874d9b6](https://github.com/ChristopherVR/ooxml/commit/874d9b6655a9bee8f43826b588a2c15131f5fcde))
- **chart:** Edit several trendlines and custom error-bar sources ([cb341f8](https://github.com/ChristopherVR/ooxml/commit/cb341f80f00f10f7a44fc3cc012efb2a3cdf6b6c))
- **ui:** Describe the pptx inspector fill section once ([742d965](https://github.com/ChristopherVR/ooxml/commit/742d965d4a172aceec2e1c5011ff4351fff3c65e))
- **ui:** Draw the pptx ribbon tab row on office-ui-ribbon ([bb31df6](https://github.com/ChristopherVR/ooxml/commit/bb31df6ef627b020fc51ba7833b8bc9108ae5fb5))
- **ui:** Add headless presentation controllers for pptx ([5d1cdad](https://github.com/ChristopherVR/ooxml/commit/5d1cdad9989590677cdab72d494645484592c06e))

### Bug Fixes

- **ui:** Return a mutable stroke list from presentationInkOnSlide ([6798de9](https://github.com/ChristopherVR/ooxml/commit/6798de9282b73747b19c8e27c1ee39e093e065c7))

### Testing

- **pptx:** Follow the shared ribbon tab row and catalogue ids in tests ([af9a13e](https://github.com/ChristopherVR/ooxml/commit/af9a13ed9fbb5bbe0205652a8aaf192a15dfb36d))

## [1.52.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.52.1) - 2026-11-15

### Bug Fixes

- **ui:** Print a paused stage video's poster in the vector pdf ([1c83f8e](https://github.com/ChristopherVR/ooxml/commit/1c83f8e40b18042dc6a29dee11f8a1c664ef5d4e))
- **ui:** Keep cjk text in vector pdf export as a picture with text ([a3a5072](https://github.com/ChristopherVR/ooxml/commit/a3a5072c420c715b6a647117d6d9cfe670b570db))

## [1.52.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.52.0) - 2026-11-15

### Features

- **text:** Decode font embedding permissions from os/2 fstype ([a32b9ed](https://github.com/ChristopherVR/ooxml/commit/a32b9eda03739888963d9a9903b660527aeeac5b))
- **ui:** Show licence-restricted embedded fonts in embed fonts panel ([4856eef](https://github.com/ChristopherVR/ooxml/commit/4856eef2afa4d1779c766d873331dd884f42c846))
- **ui:** Substitute and announce licence-restricted embedded fonts ([e60f146](https://github.com/ChristopherVR/ooxml/commit/e60f1469249299383f7b7c282123b50e739b42dd))
- **ui:** Paste rich text into pptx text boxes and copy shapes outward ([c9142fc](https://github.com/ChristopherVR/ooxml/commit/c9142fc47b7f42b6a3b1199e1c40bf2c2d1a447c))
- **ui:** Add selection-aware format pane model and section element ([f65b923](https://github.com/ChristopherVR/ooxml/commit/f65b923ec579719dfba4dcad87edc6e7a6f429e9))
- **ui:** Share a rich table cell editor with tab moves and tsv paste ([f5b1246](https://github.com/ChristopherVR/ooxml/commit/f5b1246f1a72df43382a8b04d58248e24fba3d74))
- **ui:** Add vector pdf export for powerpoint slides ([4855979](https://github.com/ChristopherVR/ooxml/commit/4855979dc783223b17ec4455be0038d207a1ad12))
- **pptx:** Save presentations as vector pdf in all five bindings ([4980339](https://github.com/ChristopherVR/ooxml/commit/49803398cc04c5301315eb160a1f838e58c3dc37))
- **ui:** Report pptx pdf approximations as codes with a range dialog ([193aa72](https://github.com/ChristopherVR/ooxml/commit/193aa72e1aecc86810f0cd075ffd413a4d643b1d))
- **ui:** Share the pptx pdf options step and keep toast text exact ([4947742](https://github.com/ChristopherVR/ooxml/commit/4947742c1bc6487b07463ae97eed471435fc9525))
- **docx:** Compute docproperty field results ([85cbc00](https://github.com/ChristopherVR/ooxml/commit/85cbc009104b91bb09031d014f30125d4f9702bf))
- **ui:** Find and replace in headers, footers, notes and text boxes ([e5b5e1b](https://github.com/ChristopherVR/ooxml/commit/e5b5e1b41da07494f143afc815200b9cb911b0ca))
- **ui:** Paste word lists, styles and run formatting as word does ([e618081](https://github.com/ChristopherVR/ooxml/commit/e6180814fb56aa41d0a305d53b9f37184dc7fded))
- **ui:** Add word paste options and paste special ([c609ffb](https://github.com/ChristopherVR/ooxml/commit/c609ffb0b32a4c629dac31cfedadadaad42a3f16))
- **ui:** Crop pictures and choose their text wrapping in word ([acb90d5](https://github.com/ChristopherVR/ooxml/commit/acb90d570de35e968dfaad5984235d5f3c035a8a))
- **ui:** Drop or paste a picture file onto a word page ([880cfce](https://github.com/ChristopherVR/ooxml/commit/880cfced958e9bedd04b91e3bff6568efa856947))
- **docx:** Follow tel and ftp hyperlinks on ctrl+click ([165b2f9](https://github.com/ChristopherVR/ooxml/commit/165b2f943306bf52f296573734d8abdeb19c4cb2))
- **docx:** Convert footnotes and endnotes ([33e6d17](https://github.com/ChristopherVR/ooxml/commit/33e6d174072b096459d5ca398d2a77c0a9e45ed5))
- **docx:** Add picture watermarks ([61acdd1](https://github.com/ChristopherVR/ooxml/commit/61acdd1a2980be32958a9ba1486f5a52f74e5f71))
- **ui:** Add word's document inspector to file > info ([ff515cb](https://github.com/ChristopherVR/ooxml/commit/ff515cb00d68cae75650b9aba1a3d8e252a65ed4))
- **ui:** Add an opt-in cards look for the office chrome ([3a994b8](https://github.com/ChristopherVR/ooxml/commit/3a994b8a24084a9e41e18fe3b96b4e614779fa47))
- **ui:** Add japanese and korean chart format pane strings ([7975e96](https://github.com/ChristopherVR/ooxml/commit/7975e96e98406e587e77fedee43d1e63f351b014))
- **i18n:** Add japanese and korean powerpoint ui locales ([4d37b48](https://github.com/ChristopherVR/ooxml/commit/4d37b48d3d6eb0fae9bb95b19cd302b6c357b501))

### Bug Fixes

- **pptx:** Stand in for more office fonts with measured look-alikes ([c85e448](https://github.com/ChristopherVR/ooxml/commit/c85e44819ea377585d68aee721e5006991f294b8))
- **ui:** Number pasted list items before the deck is reloaded ([d549833](https://github.com/ChristopherVR/ooxml/commit/d5498337c62a1421fb4925dfbde14bd117a5304c))
- **ui:** Leave font and paragraph out of the table format pane ([4b3bf42](https://github.com/ChristopherVR/ooxml/commit/4b3bf4200648c510f2effb653fb1f87e6675fd79))
- **ui:** Show the object format section only for ole objects ([b280cc7](https://github.com/ChristopherVR/ooxml/commit/b280cc7d16738604f5e5c4275b6e8c8feaec14aa))
- **pptx:** Autocorrect, format off and ctrl+v for rich table cells ([73c3358](https://github.com/ChristopherVR/ooxml/commit/73c3358018687d031d7664135bf23e0abbeaa454))
- **ui:** Read embedded deck fonts and restore live styles in pdf export ([5d5c1e2](https://github.com/ChristopherVR/ooxml/commit/5d5c1e24858c0e971bedc504db84e947bf2b6ad5))
- **pptx:** Keep run markup when an edited table cell is saved ([5d6faae](https://github.com/ChristopherVR/ooxml/commit/5d6faae0d06ce029adfb8af41616180612e66720))
- **docx:** Keep east asian paragraph toggles through the editor ([5c89de1](https://github.com/ChristopherVR/ooxml/commit/5c89de178b7434903583ba1d93c9d6abfcdbcfcc))
- **docx:** Keep docproperty results that name no property ([7d9d938](https://github.com/ChristopherVR/ooxml/commit/7d9d938869b2250648c38e8bb44686d3a0af4ea8))
- **docx:** Follow more of word's autonum and listnum counting ([df01245](https://github.com/ChristopherVR/ooxml/commit/df0124589683ef783e04d58364f6391c18e11d49))
- **ui:** Keep find's story editor in step with the focus ([86aaa04](https://github.com/ChristopherVR/ooxml/commit/86aaa04d143de0d5413825c5b47e44b25df2b913))
- **ui:** Leave pasted normal paragraphs unstyled and test the save ([5c5914f](https://github.com/ChristopherVR/ooxml/commit/5c5914f93a106bd0ab69bf3034b1f0646b047105))
- **ui:** Keep format picture out of the wrap text menu group ([e1dad3b](https://github.com/ChristopherVR/ooxml/commit/e1dad3b77499144077b8a29643c83ee0a14449f9))
- **ui:** Select inline pictures in print layout and skip vml pictures ([979b21e](https://github.com/ChristopherVR/ooxml/commit/979b21eb37bf0a710049887a8f497e3d32371c03))
- **ui:** Apply document information only when a step changes it ([310a3e0](https://github.com/ChristopherVR/ooxml/commit/310a3e008f031bd9a0e01be7932f434f013a8eeb))
- **ui:** Show the cell margins a table inherits in the table dialogs ([d579c88](https://github.com/ChristopherVR/ooxml/commit/d579c88429fe7bd12f5526c65c057c9144557318))
- **ui:** Dock floating format panes inside the cards look's gap ([903c4d9](https://github.com/ChristopherVR/ooxml/commit/903c4d94fe5980db75f638e4eaa87746fb64a902))
- **ui:** Handle a failed clipboard picture the clipboard never reads ([f260422](https://github.com/ChristopherVR/ooxml/commit/f260422d6c143881473b39cb6220818671626a32))
- **ui:** Bound the waits of the vector pdf export so it cannot hang ([ecbe295](https://github.com/ChristopherVR/ooxml/commit/ecbe2955630e80608badf5cd546f7cfaf640581a))
- **ui:** Draw only the target in vector pdf element pictures ([7150877](https://github.com/ChristopherVR/ooxml/commit/7150877215ecbde41fffdb5895c00093005cecb1))

### Performance

- **ui:** Build one styled clone per slide for vector pdf pictures ([235f7d8](https://github.com/ChristopherVR/ooxml/commit/235f7d8ea2326504f75eb389f4e16bcd31a79104))

### Refactor

- **ui:** Split format panel table and add selection helper ([38e3dea](https://github.com/ChristopherVR/ooxml/commit/38e3deaf9ca80c767cad6131f8a94cadde16c57f))
- **ui:** Split the vector pdf slide collector ([78cd6f5](https://github.com/ChristopherVR/ooxml/commit/78cd6f563bddc9865ccfd5a32ba88f438c510013))

### Testing

- **ui:** Keep the slide package when its clipboard picture fails ([ca6dd3f](https://github.com/ChristopherVR/ooxml/commit/ca6dd3f9778f38a326cefed9eb05290ded1bc1e5))

## [1.51.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.51.1) - 2026-11-14

### Bug Fixes

- **ui:** Recompute stand-in tracking when a webfont loads ([37646d6](https://github.com/ChristopherVR/ooxml/commit/37646d6a23ac4db4576aca88b02a04cb5e296873))
- **pptx:** Stand in for aptos with its measured look-alike ([f276739](https://github.com/ChristopherVR/ooxml/commit/f2767394ceff3a6a1d291f34e43fced2a6a4c2a2))
- **ui:** Settle stand-in tracking before the new face paints ([17e36b3](https://github.com/ChristopherVR/ooxml/commit/17e36b3042cd4958f4b5182785887c2ba0ad8098))
- **pptx:** Request the aptos look-alike bold at weight 650 ([a93f4d8](https://github.com/ChristopherVR/ooxml/commit/a93f4d8fcf6c09d96deb4d69664e5a5527894091))
- **ui:** Lay out ribbon column stacks with grid for safari and firefox ([931aea5](https://github.com/ChristopherVR/ooxml/commit/931aea52ebfdcca7ff3c70bccab5c05f6bffbdda))

## [1.51.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.51.0) - 2026-11-13

### Features

- **ui:** Share the find text highlight decision ([3d84b82](https://github.com/ChristopherVR/ooxml/commit/3d84b8209865d05777c795c215f5d9a4adc9dbd9))
- **ui:** Add the building-block shell state and live-option rules ([59b0a9d](https://github.com/ChristopherVR/ooxml/commit/59b0a9d4d85c055733c492bb2c06c29f88b0c849))
- **ui:** Share per-element render error containment for pptx ([cd574ab](https://github.com/ChristopherVR/ooxml/commit/cd574ab53e4e5eb5edfbfc39d315d0fec28f765e))

### Refactor

- **ui:** Drop the building-blocks find element outline ([8ce58cd](https://github.com/ChristopherVR/ooxml/commit/8ce58cd0b7a765909d5cfaa977f31ed9df10e42f))

### Testing

- **pptx:** Prove element render error containment in every demo ([baa7417](https://github.com/ChristopherVR/ooxml/commit/baa7417cc2adfcd005d322dffc00028dbb75cee2))

## [1.50.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.50.0) - 2026-11-13

### Features

- **ui:** Expose the word title bar as a css part ([cc98936](https://github.com/ChristopherVR/ooxml/commit/cc98936da0766c8bbe29c5dcbeacd74510633e8b))
- **pptx:** Add ribbon display options to every binding ([b374382](https://github.com/ChristopherVR/ooxml/commit/b374382d21e8d1c1e23068c339883ec4cff2849a))
- **pptx:** Zoom at the pointer and drag to pan the slide viewport ([73bc446](https://github.com/ChristopherVR/ooxml/commit/73bc4465d33c6c9ba2e2b77b3b36a77dde37a658))
- **pptx:** Zoom out to 10% and show a new slide from its top-left ([20cbb04](https://github.com/ChristopherVR/ooxml/commit/20cbb044810058cf282af27efd387bd4983f3375))
- **pptx:** Offer supported font weight variants ([#280](https://github.com/ChristopherVR/ooxml/issues/280)) ([c66bb54](https://github.com/ChristopherVR/ooxml/commit/c66bb54b85a8165969f6e4a6549ddd53b00fcc09))
- **docx:** Expose read aloud through the building blocks ([01dc2ed](https://github.com/ChristopherVR/ooxml/commit/01dc2edb2618a74273841147670dd2fd4976b128))
- **xlsx:** Host-owned context menus and workflow operations ([18854c4](https://github.com/ChristopherVR/ooxml/commit/18854c444095dfaea70f087f3c868211316436a7))
- **pptx:** Host-owned workflows in useViewerBuildingBlocks ([781b14f](https://github.com/ChristopherVR/ooxml/commit/781b14f0d2e1c07746b9d9da9afedf499e30fc02))
- **pptx:** Acknowledge asynchronous saves by revision ([7a581e9](https://github.com/ChristopherVR/ooxml/commit/7a581e9436000ee16ac8612f7fa8b6d6b20086be))
- **visio:** Expose an awaited inline text commit ([8e3a23b](https://github.com/ChristopherVR/ooxml/commit/8e3a23b58cb054f8ab51f0e74e0f681bea47d659))
- **xlsx:** Filter and extend the native context menu ([554d354](https://github.com/ChristopherVR/ooxml/commit/554d354d5f2ec8ce9146ce43645301b379f71d11))
- **pptx:** Host-owned chart insertion in useViewerBuildingBlocks ([24b8ad6](https://github.com/ChristopherVR/ooxml/commit/24b8ad6b9144f01f26d79e0ad02178becedcbed7))
- **docx:** Export the read aloud result types ([d33509f](https://github.com/ChristopherVR/ooxml/commit/d33509f5fbcd68d94c6e600c6b94cd0ad9b1fcba))
- **xlsx:** Make replace validation configurable ([093f478](https://github.com/ChristopherVR/ooxml/commit/093f4782640506ab8274134f70ad4abb8a2e4e50))
- **docx:** Make read aloud stop on edit configurable ([cf73e1b](https://github.com/ChristopherVR/ooxml/commit/cf73e1bf4165f7244b336939f09c711a0f2c8cf4))
- **pptx:** Host operations for protection, properties, fonts and signatures ([6bb4c28](https://github.com/ChristopherVR/ooxml/commit/6bb4c28a12b00e709aec5daf3a679910915bf98a))
- **pptx:** Host-owned slide show dialogs in building blocks ([e758425](https://github.com/ChristopherVR/ooxml/commit/e7584257450d4042d8099cf386e2b23dd75fd0fe))
- **ui:** Add the shared pptx building-blocks session ([c7001c3](https://github.com/ChristopherVR/ooxml/commit/c7001c316a12e3afbb0aa6627bf55dc331a02370))
- **ui:** Add the shared hyperlink patch for building blocks ([e7dbebb](https://github.com/ChristopherVR/ooxml/commit/e7dbebb11501c2dd88b90e468542389a03534559))
- **ui:** Register the pptx dialog operations as building-block groups ([2226646](https://github.com/ChristopherVR/ooxml/commit/2226646334bc76e04d722d8d93207117501883df))

### Bug Fixes

- **pptx:** Draw no slide on the hidden editing canvas during a show ([#279](https://github.com/ChristopherVR/ooxml/issues/279)) ([25f963b](https://github.com/ChristopherVR/ooxml/commit/25f963ba9a91666fcc1d1f0c9173e385cac84cf0))
- **pptx:** Bring the viewer props manifest and two tests back in step ([8d88acc](https://github.com/ChristopherVR/ooxml/commit/8d88accd078305ed0b772bdec354966ddf226004))
- **visio:** Report a draft dropped by a document switch ([bfd488e](https://github.com/ChristopherVR/ooxml/commit/bfd488e4412caf80a2cb8b4bf9d4d9330104ae7a))
- **visio:** Open inline text on double-click and keep read-only drafts ([513291c](https://github.com/ChristopherVR/ooxml/commit/513291cf9a805ec862361366350501f3f8c081a3))

### Refactor

- **pptx:** Share signature parsing and password rules across bindings ([234881c](https://github.com/ChristopherVR/ooxml/commit/234881cd9d4d147fb297c73f66b3fc3116aae4e2))
- **pptx:** Share the find outline and media file helpers ([13b7962](https://github.com/ChristopherVR/ooxml/commit/13b796295cd1ddb543b5e658cf53ea912ea18394))

### Documentation

- Correct outdated statements across the repository ([6ea98f5](https://github.com/ChristopherVR/ooxml/commit/6ea98f59c35894f7c2dc3e1037d82b17a482a80c))

## [1.49.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.49.1) - 2026-11-12

### Features

- **pptx:** Add rich table cells, custom geometry and new chart parts ([#278](https://github.com/ChristopherVR/ooxml/issues/278)) ([d6c6786](https://github.com/ChristopherVR/ooxml/commit/d6c6786b56b4642eaec1af6c78cd21a067eb0c17))

### Bug Fixes

- **chart:** Offer only the label positions a chart group accepts ([c6894c9](https://github.com/ChristopherVR/ooxml/commit/c6894c9b2bda96dc49b77a0a9e76b48e9903f2bd))

### Testing

- **ui:** Pin flipped-shape text compensation in the dom renderer ([3d5b096](https://github.com/ChristopherVR/ooxml/commit/3d5b096f41e12744ce911dd83394d3bc57b2b3a1))

## [1.49.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.49.0) - 2026-11-11

### Features

- **pptx:** Export a slide thumbnail building block in every binding ([#242](https://github.com/ChristopherVR/ooxml/issues/242)) ([f717202](https://github.com/ChristopherVR/ooxml/commit/f717202d7af2cbb01b65cf2d02f598bff1dbb492))

## [1.48.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.48.1) - 2026-11-09

### Bug Fixes

- **pptx:** Keep one contain and will-change value in html2canvas clones ([7129533](https://github.com/ChristopherVR/ooxml/commit/7129533670636115ba3e9e10f94e5ff24871de49))

### Dependencies

- **deps:** Merge dependabot development group and jsdom 31 ([eb65de6](https://github.com/ChristopherVR/ooxml/commit/eb65de67a495cbd4d775c995d5ac25f08322fbf9))
- **deps:** Bump the production-minor-and-patch group with 25 updates ([4046ca3](https://github.com/ChristopherVR/ooxml/commit/4046ca399665d485da35696889c0212cc6526f63))
- **deps:** Hold jsdom at 30 and refresh viewer preflight for tailwind ([33351a8](https://github.com/ChristopherVR/ooxml/commit/33351a8a874315b0355ca699fed1a4548a23375e))

### Chores

- **deps-dev:** Bump jsdom from 30.1.3 to 31.0.0 ([a0dcba1](https://github.com/ChristopherVR/ooxml/commit/a0dcba1ff6d84e4a025f0cb183f831c9da5c3938))
- **deps-dev:** Bump the development-minor-and-patch group with 15 updates ([f9d1598](https://github.com/ChristopherVR/ooxml/commit/f9d15981d99b0dee22754c9711ed1755ae5d666a))

## [1.48.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.48.0) - 2026-11-08

### Features

- **pptx:** Add picture fills, links, shared media and SVG pictures to new elements ([05ceae1](https://github.com/ChristopherVR/ooxml/commit/05ceae1f210c431fab83f2a5abda90170da0a285))

### Testing

- **ui:** Give the chart parity test a 300s budget on loaded runners ([88cdfd2](https://github.com/ChristopherVR/ooxml/commit/88cdfd299efce6df2434957b0bb4847fb5915d23))

## [1.47.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.47.0) - 2026-11-07

### Features

- **ui:** Start document webfonts while the file parses ([b26b5e4](https://github.com/ChristopherVR/ooxml/commit/b26b5e4a5aa141c4311dad9ccd4f074f0d768515))
- **ui:** Add a trust center font toggle to word, excel and visio ([911ad27](https://github.com/ChristopherVR/ooxml/commit/911ad27252f8de09c97c66bdfd57a24a995af47a))

### Bug Fixes

- **angular:** Edit text in its own font instead of a plain textarea ([24ba701](https://github.com/ChristopherVR/ooxml/commit/24ba701aebd4588870dfb7e976880779de97f74c))

## [1.46.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.46.0) - 2026-11-07

### Features

- **text:** Share the webfont fallback with word, excel and visio ([296264b](https://github.com/ChristopherVR/ooxml/commit/296264b25560c6cd274bf5df62e94300783ef6bb))

## [1.45.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.45.0) - 2026-11-06

### Features

- **drawingml:** Share powerpoint's measured dash patterns ([9c36464](https://github.com/ChristopherVR/ooxml/commit/9c364649697f675ecea811c807188cb083c91078))
- **ui:** Match dashed square-cap ends and dash phase on straight lines ([7ea4139](https://github.com/ChristopherVR/ooxml/commit/7ea4139a8a759e8dbdec1650b6d6c7f792084d43))
- **ui:** Fit arch and circle text to its arc and space lines one pitch apart ([816e254](https://github.com/ChristopherVR/ooxml/commit/816e2541fc6af4dce45b8b3c2fa7896f650d5cb4))
- **ui:** Add a trust center option for downloading webfonts ([e260f16](https://github.com/ChristopherVR/ooxml/commit/e260f16f564e115657f8c60a4c8513ff9c4ddaf2))

### Bug Fixes

- **ui:** Paint path="shape" gradients as PowerPoint does in every binding ([9fd7ea8](https://github.com/ChristopherVR/ooxml/commit/9fd7ea856540a27e4f0d33eb853b66fa5bdef842))
- **ui:** Pick the half or tip of arch, button and circle warps by angle ([375745d](https://github.com/ChristopherVR/ooxml/commit/375745dea16581529709f749ea1f2545c45ca368))
- **ui:** Snap the text body top and round exact pitches like powerpoint ([0107cac](https://github.com/ChristopherVR/ooxml/commit/0107cac0576a4e0d8f0a391d7e84ccf79a46a18e))
- **ui:** Drop the unused getShapeType import from fill-style ([72cd226](https://github.com/ChristopherVR/ooxml/commit/72cd2267c28a141452b6af302079080a9a4af6f7))
- **ui:** Clear the open code scanning alerts ([078f8a4](https://github.com/ChristopherVR/ooxml/commit/078f8a4c3311169fc9e87575470d3bc86719a3ff))
- **ui:** Size the status bar's hidden text from tokens ([8607ec4](https://github.com/ChristopherVR/ooxml/commit/8607ec451b67613569850cf6588564854ad6ad76))
- **ui:** Place mixed-size exact-spaced lines on powerpoint's baseline ([72685f2](https://github.com/ChristopherVR/ooxml/commit/72685f21457b5709a7e478642365c4341b185a49))
- **pptx:** Wait for a deck's webfonts before showing it ([995b977](https://github.com/ChristopherVR/ooxml/commit/995b977e12041a798744eb9704d4d5735cd52a1a))
- **ui:** Keep the empty line after a paragraph's trailing line break ([32e238d](https://github.com/ChristopherVR/ooxml/commit/32e238d58c85b9515c3a58f30aa221a79e5c2e82))
- **ui:** Size a trailing break's empty line from the break, like powerpoint ([b3bc5b4](https://github.com/ChristopherVR/ooxml/commit/b3bc5b474ab772157876fdaf17b9e2fbe12771a5))
- **ui:** Break lines where powerpoint does when the deck font is missing ([40765e7](https://github.com/ChristopherVR/ooxml/commit/40765e7ac295ca1c6ee4346cd95109fd7be7d951))

### Documentation

- Disclose every outbound request in PRIVACY.md ([eb1810b](https://github.com/ChristopherVR/ooxml/commit/eb1810bd3dd1ede67a8c4872f3fe5daa64472fe1))

### Testing

- Settle webfont face check on linux and drop flaky namespace spy ([714f09a](https://github.com/ChristopherVR/ooxml/commit/714f09ab0d5e8fe0de033b000b07f83753f21e6c))

## [1.44.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.44.0) - 2026-11-06

### Features

- **ui:** Morph lines through arrowhead and dash changes like PowerPoint ([c20750d](https://github.com/ChristopherVR/ooxml/commit/c20750d627c898007701f718da9220adc401f200))
- **ui:** Re-path morphing elbow and curved connectors per frame ([cbe44aa](https://github.com/ChristopherVR/ooxml/commit/cbe44aa9df0f4e9af5ca3eb789bce05ce28b16f5))
- **ui:** Grow morphing lines and connectors ahead of their progress ([a6eb99a](https://github.com/ChristopherVR/ooxml/commit/a6eb99a144ba262d1f0d2be31ed66642614082e3))
- **ui:** Paint shadow and glow along gradient, pattern and picture shapes ([2e81d32](https://github.com/ChristopherVR/ooxml/commit/2e81d325e92948d82a0f5e584e672349fbdf7ca0))
- **ui:** PowerPoint-style media control bar on the editor canvas ([7c71c7f](https://github.com/ChristopherVR/ooxml/commit/7c71c7fb6f8ea8346afc9281a86bba00eac64a74))
- **ui:** Draw the table style effectRef shadow on the table frame ([30b9df8](https://github.com/ChristopherVR/ooxml/commit/30b9df883501814c38d715a3795876bc4b7c97e3))
- **ui:** Dissolve a morphing silhouette shadow between both ends ([18a792a](https://github.com/ChristopherVR/ooxml/commit/18a792aaa4cd5f631d83fc8701e1e37461e0636f))

### Bug Fixes

- **ui:** Give each vanilla connector render its own marker ids ([d198e93](https://github.com/ChristopherVR/ooxml/commit/d198e93eb8866d32035836372c740bc622022627))
- **ui:** Stop table borders adding a pixel to every row ([dc2fdd7](https://github.com/ChristopherVR/ooxml/commit/dc2fdd7b5754c735a14c1b1a686122abdeea92dc))
- **ui:** Lay missing legacy East Asian fonts out on their named metrics ([adec110](https://github.com/ChristopherVR/ooxml/commit/adec11017ea2b59b0bb78248752c7ee2dac74e38))
- **ui:** Anchor pure equation shapes with the text body in every binding ([4fd9d8f](https://github.com/ChristopherVR/ooxml/commit/4fd9d8f0ecce22ce5393ad68f3ec0024c7be2653))
- **ui:** Paint outer shadow and glow along non-rectangular shapes ([6d4cc12](https://github.com/ChristopherVR/ooxml/commit/6d4cc12f49235b799444706b3c3a0fa0c699be16))
- **ui:** Snap every rect edge to exact EMU and draw lines with flat caps ([3217686](https://github.com/ChristopherVR/ooxml/commit/32176861683f9e8dd566331bdae36a6e5135f7f1))
- **svelte:** Paint warped text with svg fill instead of css color ([9830dd6](https://github.com/ChristopherVR/ooxml/commit/9830dd6efe0c55c29ffaec4798cc66d06be31c6f))
- **ui:** Hit-test silhouette shapes on their geometry, not their box ([638f6bf](https://github.com/ChristopherVR/ooxml/commit/638f6bf73bffaa64d439caa23a45f7ae465cc5f8))
- **ui:** Match PowerPoint's dash lengths and cap handling ([6ff7e23](https://github.com/ChristopherVR/ooxml/commit/6ff7e23e91513260a7f2c52358d9261ce04667ad))
- **ui:** Match PowerPoint table style fills, double lines and tblBg span ([a30f8ca](https://github.com/ChristopherVR/ooxml/commit/a30f8ca02ef08ed6e056afec123d89add435c444))
- **ui:** Snap group child strokes by their absolute position ([061ae7e](https://github.com/ChristopherVR/ooxml/commit/061ae7e5a6d6edbc1c431761e54732c25191d554))
- **ui:** Draw nineteen text warps as measured top and bottom paths ([01eb409](https://github.com/ChristopherVR/ooxml/commit/01eb409b2c24f2697d2c094ee2729b9193deb046))
- **ui:** Place arch warps on the box ellipse and draw the pours as paths ([00027ff](https://github.com/ChristopherVR/ooxml/commit/00027ffead543d98c51f71e6f09f366c5b8beb4b))
- **ui:** Put the inner shadow on the edge the offset points to ([1983da4](https://github.com/ChristopherVR/ooxml/commit/1983da4650d9b80bd41eb0d7e222fb744b6136b7))
- **ui:** Keep the shadow and glow of a morphing shape painted as a silhouette ([0f8f76d](https://github.com/ChristopherVR/ooxml/commit/0f8f76d5fe5842503983c6e7a24a89ca48e19472))
- **ui:** Place table cell paragraphs on PowerPoint's baselines ([eb41b49](https://github.com/ChristopherVR/ooxml/commit/eb41b49d1ae40af08614dfcfcc2d01f65871a97e))
- **text:** Lay missing Office fonts out on their own metrics ([83c4f02](https://github.com/ChristopherVR/ooxml/commit/83c4f029a0c2975e62ca1ae7a50f5f58f13ad732))
- **ui:** Stroke split-layout presets along their stroked paths only ([68ad9aa](https://github.com/ChristopherVR/ooxml/commit/68ad9aa2f908a43fe9a0cfd0b24250b704bb1159))
- **react:** Inset raw-xml table cell margins by half the border ([7586b55](https://github.com/ChristopherVR/ooxml/commit/7586b558531ba54188968e79cda431907d7269aa))
- **ui:** Stop flowing a:linkedTxbx text, as PowerPoint ignores it ([2eeabbb](https://github.com/ChristopherVR/ooxml/commit/2eeabbbebfdd5e9f9a4d11848f3e655efe906ea8))
- **ui:** Hide the vanilla ole action bar until hover or focus ([ab01b8f](https://github.com/ChristopherVR/ooxml/commit/ab01b8f2c05d01ea34ae7b062cb009301c132681))
- **ui:** Refit the morph line reach for small ratios, turns and flips ([6d05357](https://github.com/ChristopherVR/ooxml/commit/6d0535756f10d4c0339c18a26462cd260a76ee1d))
- **ui:** Start dashed closed outlines where powerpoint does ([7246a37](https://github.com/ChristopherVR/ooxml/commit/7246a37eef1465dfed5031387b948c62d0e71743))
- **ui:** Draw ring, circle pour and circle warps from powerpoint's paths ([b88ba97](https://github.com/ChristopherVR/ooxml/commit/b88ba97078ec6d98110d199f355b158759b242a2))
- **ui:** Drop the clip-edge hairline from silhouette shapes ([8ac3333](https://github.com/ChristopherVR/ooxml/commit/8ac33334d832c07b0e5c3d858199ea18221f7fdf))
- **ui:** Blur inner shadows by PowerPoint's 0.327 of blurRad ([9abfd06](https://github.com/ChristopherVR/ooxml/commit/9abfd06d3dc20dc5e16850ff9fca49f81c7c5360))
- **ui:** Scale silhouette layers by attribute, not flood-opacity ([cab1b96](https://github.com/ChristopherVR/ooxml/commit/cab1b96e7414bc22bd6708e0743cdf8341264e89))
- **ui:** End table cells at the last baseline plus descent ([1e909c7](https://github.com/ChristopherVR/ooxml/commit/1e909c7da81f1a93e38a007f0f37bf99567e5119))
- **react:** Put the table style shadow on the element frame ([a45cb2f](https://github.com/ChristopherVR/ooxml/commit/a45cb2f5df60957b63e1c69b597accf4a0410f4e))
- **ui:** Place the table gradient from the laid-out row heights ([9b032e6](https://github.com/ChristopherVR/ooxml/commit/9b032e6d33119afbb295193d51d0e3c431b540b2))
- **ui:** Veil lighten and darken sub-paths over gradient and picture fills ([d9d80ab](https://github.com/ChristopherVR/ooxml/commit/d9d80ab90f9d11b64f63b6ec902a9647902b39b6))
- **ui:** Paint gradients the way PowerPoint does and fix blank rect path ([0f1e8d8](https://github.com/ChristopherVR/ooxml/commit/0f1e8d877e87edeae94bbb59890a078ca581cbc6))
- **ui:** Give every painted copy of a slide its own svg def ids ([a58124a](https://github.com/ChristopherVR/ooxml/commit/a58124a1b0bbb8a8d0c45d92fdebc0d7001e5188))

### Refactor

- **ui:** Route embedded font injection through the shared sheet ([63263a2](https://github.com/ChristopherVR/ooxml/commit/63263a2f3fe808b7c0353395c407d611a5bf0e35))
- **ui:** Paint warped text runs with resolveWarpRunPaint everywhere ([c2b5281](https://github.com/ChristopherVR/ooxml/commit/c2b5281840d26bae691f7f9edfc38591c107aed3))

### Documentation

- **ui:** Record silhouette shadow, inner shadow and morph findings ([1f9c8ac](https://github.com/ChristopherVR/ooxml/commit/1f9c8acffd25aaa0a02a07ef2b388bafab482c48))

### Testing

- **ui:** Pin powerpoint's unflowed linked text boxes in vanilla ([b70c9a8](https://github.com/ChristopherVR/ooxml/commit/b70c9a83209451a17abced474771d7ee60222fdf))

## [1.43.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.43.0) - 2026-11-06

### Features

- **ui:** Add a shared save progress label ([c280299](https://github.com/ChristopherVR/ooxml/commit/c280299cfc3ec991b415433539ebe39a578c4920))
- **ui:** Show save progress in Word, Excel and Visio ([8d137ef](https://github.com/ChristopherVR/ooxml/commit/8d137ef733febe5b1b3ab21cae4799ec8a86fb88))
- **ui:** Show save progress in the pptx status bar ([f4b4f4c](https://github.com/ChristopherVR/ooxml/commit/f4b4f4c9d39d9ac0f094604f2c921ec35932ff5e))

### Bug Fixes

- **ui:** Say Saving without a percentage until upload progress is known ([603ba38](https://github.com/ChristopherVR/ooxml/commit/603ba389aef65ef722d9c08a243a7f231501db4b))
- **pptx:** Render format-encoded datetime fields, share one date engine ([8734d72](https://github.com/ChristopherVR/ooxml/commit/8734d727d79b29cebba70866fc6837a73387a023))
- **ui:** Add the typo line gap to pptx single-line baselines ([1ce3f91](https://github.com/ChristopherVR/ooxml/commit/1ce3f91a2adbb5692399eaad05072cf6b6fd6b89))
- **vanilla:** Register deck-embedded fonts as @font-face in vanilla and svelte ([3b2640c](https://github.com/ChristopherVR/ooxml/commit/3b2640c7ac165edaf31e2fea3a40003471f66016))
- **ui:** Open message dialogs when another module copy owns the tag ([87a4165](https://github.com/ChristopherVR/ooxml/commit/87a4165e8c72dce4efaded442a3b1ee10302915b))
- **ui:** Replace three polynomial regular expressions flagged by code scanning ([3c850a8](https://github.com/ChristopherVR/ooxml/commit/3c850a8a1558264bdb27932435a48c794b531ed6))

### Refactor

- **ui:** Split morph-plan into cohesive modules ([5cfdf71](https://github.com/ChristopherVR/ooxml/commit/5cfdf71069955dec7f14e155596fd0441fa7042b))

## [1.42.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.42.0) - 2026-11-05

### Features

- **ui:** Turn the body of a flip-changing text shape in 3D ([048eb43](https://github.com/ChristopherVR/ooxml/commit/048eb4365725d1d453a609f5ae89c9863cc3f74e))
- **ui:** Carry a face change over several lines per line ([9019304](https://github.com/ChristopherVR/ooxml/commit/90193046366e3a41d3c3159a42f544f6aecf2d56))
- **ui:** Carry a turning text box glyph by glyph while its type changes ([3ace3fc](https://github.com/ChristopherVR/ooxml/commit/3ace3fce30db7dc144ef15582097ff852dade638))

### Bug Fixes

- **ui:** Spread letters, not words, in distributed text ([5057eda](https://github.com/ChristopherVR/ooxml/commit/5057eda180dfa20a83b539401a70d24cecfe1048))
- **ui:** Dissolve a morphing soft edge as two feathers ([a9647d5](https://github.com/ChristopherVR/ooxml/commit/a9647d53cda1673d051d0630c4040e4667802731))
- **ui:** Shrink a wrapped anchorCtr text block to its longest line ([00d107e](https://github.com/ChristopherVR/ooxml/commit/00d107ea1712002c7ca3a2b9b7b0bca1ab0f18e3))
- **vanilla:** Drop the abutting-edge bleed from morph overlay copies ([e826d90](https://github.com/ChristopherVR/ooxml/commit/e826d90be4410129f048cd703b3fc9032a3fdf98))
- **ui:** Stack compatLnSpc line spacing on the 1.2 pitch like PowerPoint ([24a1647](https://github.com/ChristopherVR/ooxml/commit/24a16474c2c1f33db0af61f52c75f26fd23632be))
- **ui:** Carry compound outline strands through a resizing morph ([1b230a3](https://github.com/ChristopherVR/ooxml/commit/1b230a3b032db0c4de047dab987a9f8376f48f8e))
- **ui:** Keep a morphing line at its width and fix flipped connectors ([8b42576](https://github.com/ChristopherVR/ooxml/commit/8b42576c1282c1eb2be04c811f1c8ea0485444dd))
- **ui:** Place single-spaced text on PowerPoint's per-font baseline ([320d953](https://github.com/ChristopherVR/ooxml/commit/320d953d3dbb70c5b8184ef46e32dc6a1ff7e512))
- **ui:** Paint blurred shadows and glows with powerpoint's profiles ([78e5a22](https://github.com/ChristopherVR/ooxml/commit/78e5a226675b0cd1437de66f70f2a404811888ba))
- **ui:** Snap thin pptx strokes to whole device pixels like PowerPoint ([78436fb](https://github.com/ChristopherVR/ooxml/commit/78436fb1a8519aecb966ff221fd18d8f72928e6a))
- **ui:** Keep css borders and compound strands unrounded ([c57a5e3](https://github.com/ChristopherVR/ooxml/commit/c57a5e37712c0286946c8f40364851a371d5ea76))
- **ui:** Place web-font paragraphs on their loaded font's baseline ([7d10a65](https://github.com/ChristopherVR/ooxml/commit/7d10a65ffc5e2f86e402f561e82042da0189b34a))

## [1.41.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.41.0) - 2026-11-05

### Features

- **ui:** Add a cloud files browser for file open ([3098800](https://github.com/ChristopherVR/ooxml/commit/30988003d8c1f29787ccd3606c174ec43a953cc1))
- **ui:** Open cloud files from word file open ([990b087](https://github.com/ChristopherVR/ooxml/commit/990b087998c51b155985503ffe461aded8a4284a))
- **xlsx:** Open workbooks from cloud places in File > Open ([f1b19e4](https://github.com/ChristopherVR/ooxml/commit/f1b19e495f8ac1fe43ed1a540f76ce5c6cbc2710))
- **visio:** Open drawings from cloud file providers ([f7563e7](https://github.com/ChristopherVR/ooxml/commit/f7563e70c8fbdb2475d7b211b94bf278b590de8c))
- **ui:** Add file open places for cloud providers to the pptx viewer ([ea51fde](https://github.com/ChristopherVR/ooxml/commit/ea51fde2fd2f60a3ea55b1a4591be501095ce9b8))
- **ui:** Add in-app alert, confirm and prompt dialogs ([2dd59f1](https://github.com/ChristopherVR/ooxml/commit/2dd59f18961c7e5cf9c7de10396e396bb11123ea))
- **pptx:** Add shared in-app dialogs for hyperlinks, names and deletes ([2b6419f](https://github.com/ChristopherVR/ooxml/commit/2b6419fb6e83899ad59a71d05a75b2291ee9012b))
- **ui:** Add a shared places element for file open ([a8b9b8f](https://github.com/ChristopherVR/ooxml/commit/a8b9b8f6a124235de80b55b64f72d54b057e8553))
- **ui:** Open cloud files from host code in word, excel and visio ([7e7c7ce](https://github.com/ChristopherVR/ooxml/commit/7e7c7cee8da64a4dc7127b5d208a314b5d7a2b77))
- **ui:** Expose openCloudFile on the word, excel and visio bindings ([b4837c7](https://github.com/ChristopherVR/ooxml/commit/b4837c76398c125755458861ce62679d7c179003))
- **collab:** Add the share form, invitation and join logic ([13b53f4](https://github.com/ChristopherVR/ooxml/commit/13b53f4b4e5d0a7dc8616b61c6e77d18d04d5111))
- **ui:** Share from one dialog in word, excel and visio ([c36da27](https://github.com/ChristopherVR/ooxml/commit/c36da27f78682049403978e2856f7030bdfbb358))
- **ui:** Add a shared connected services list for account pages ([4e16444](https://github.com/ChristopherVR/ooxml/commit/4e16444cafda426ee9f56ccc0f22cac17b74d1d6))
- **ui:** Show connected services on the Word, Excel and Visio Account pages ([0e66d9c](https://github.com/ChristopherVR/ooxml/commit/0e66d9cf6890ebfbced124191bad17bdba2c66b2))
- **ui:** Carry a resizing shape's outline, corners and effects in morph ([0d126d5](https://github.com/ChristopherVR/ooxml/commit/0d126d50d7858595bedbb7d67d8317a498e5cd55))
- **ui:** Add connected services labels and pptx alias for the account page ([afa8c8b](https://github.com/ChristopherVR/ooxml/commit/afa8c8b4ae6e00bbe59d50ecf51fb714ecdc9af0))
- **ui:** Show the visio account page only with storage providers ([8529f44](https://github.com/ChristopherVR/ooxml/commit/8529f443be10be98e3a6eabacb1c4cf715a2eaaf))
- **ui:** Dissolve morph shadows and glows the way powerpoint does ([28ef7e2](https://github.com/ChristopherVR/ooxml/commit/28ef7e212ea53b64d3707c841bb7597df19cac03))
- **ui:** Match powerpoint morph for freeforms, presets and flips ([3d7ecde](https://github.com/ChristopherVR/ooxml/commit/3d7ecdec231893b0b134890a0af1cb5d0bfc8fc0))

### Bug Fixes

- **pptx:** Mark a saved deck clean only once storage has stored it ([703ad1f](https://github.com/ChristopherVR/ooxml/commit/703ad1f080f57ee61b959cf131d002efc97116d5))
- **ui:** Export cloud file types from the pptx entry ([43a87ee](https://github.com/ChristopherVR/ooxml/commit/43a87eecea19951adc7efb7f3d25bddf7b65d128))
- **ui:** Ask to discard unsaved changes in an in-app dialog ([58fa17f](https://github.com/ChristopherVR/ooxml/commit/58fa17fd4331ef37c524756f88bb97e719faa0f3))
- **vue:** Replace browser dialogs with the in-app dialogs ([d88bebd](https://github.com/ChristopherVR/ooxml/commit/d88bebd69824e370f4d05132490a8743dcb73cbf))
- **teams:** Ask confirmations and names in in-app dialogs ([e49d9ba](https://github.com/ChristopherVR/ooxml/commit/e49d9ba2461186761dcaeb10d9ba3a1f285b5f71))
- **ui:** Show message dialogs as native modals in the host's tree ([4a025fe](https://github.com/ChristopherVR/ooxml/commit/4a025fe2caaf9ffa008ad63d366b87691d930a86))
- **teams:** Carry on with the navigation held back by unsaved edits ([aa95138](https://github.com/ChristopherVR/ooxml/commit/aa95138ea4bfd368318d8e94ed94ebfd83048be2))
- **ui:** Colour cloud file badges by office app ([f0efde2](https://github.com/ChristopherVR/ooxml/commit/f0efde241554ff3e1658c67a417d0f4ec17f4480))
- **pptx:** Refuse handle edits on a read-only viewer in every binding ([6a4df10](https://github.com/ChristopherVR/ooxml/commit/6a4df10f07abdc8021009b20b6070f33561d4b92))
- **ui:** Keep file open place tabs legible on every backstage ([087fd74](https://github.com/ChristopherVR/ooxml/commit/087fd74b0246c909e788c253c2827180b2bb91c4))
- **visio:** Avoid polynomial regexes flagged by code scanning ([07e58bd](https://github.com/ChristopherVR/ooxml/commit/07e58bdb618e7bebdca45989964739cc30ac3db1))
- **ui:** Stack morph crossfades in the overlay's own order ([51b2179](https://github.com/ChristopherVR/ooxml/commit/51b217928d7441497c7fd1d0313225cf8441c086))
- **ui:** Carry restyled morph text by its lines, not its box ([d5000f2](https://github.com/ChristopherVR/ooxml/commit/d5000f2f216a151e5f4487034d6949f138d3c888))
- **ui:** Match PowerPoint 16 morph timing curves ([8df0ae8](https://github.com/ChristopherVR/ooxml/commit/8df0ae8e1d241dbee5805d35446fa0368b2385bf))
- **ui:** Carry rewrapped morph text in the pieces that share a line ([0d50536](https://github.com/ChristopherVR/ooxml/commit/0d5053625ddfa334a426a1b2836c7c01ac3e11de))
- **pptx:** Show the read-only badge in the Angular and vanilla ribbon ([58106ec](https://github.com/ChristopherVR/ooxml/commit/58106ec434b911888b481355ab10b8a42b38634d))
- **ui:** Mark the modify-password field as not an account password ([dc27475](https://github.com/ChristopherVR/ooxml/commit/dc274754937ab97d397cdc52d8276927fd6e0cb3))
- **ui:** Blend translucent gradient stops straight like PowerPoint ([6cffb08](https://github.com/ChristopherVR/ooxml/commit/6cffb08922307a9fa9fada2716b7f90b94bbb22d))
- **ui:** Carry anchored, indented and justified rewrapped text in pieces ([ad5171d](https://github.com/ChristopherVR/ooxml/commit/ad5171def20103aba6d01af0eabd193247367bea))
- **ui:** Carry morph text apart from shape bodies and under covers ([932e615](https://github.com/ChristopherVR/ooxml/commit/932e61552cda02a99ee7ed765e079e52629b4093))
- **ui:** Restore the frame paragraph indent flag the baseline reads ([947e5d3](https://github.com/ChristopherVR/ooxml/commit/947e5d39e5eb057193b039b597d904907080633b))
- **deps:** Update emf-converter to 4.25.3 ([e51a619](https://github.com/ChristopherVR/ooxml/commit/e51a6192b3a531022b3677753e79b6a015233b9d))
- **ui:** Use tokens in the share dialog and refresh the manifest ([847540b](https://github.com/ChristopherVR/ooxml/commit/847540b8bf16d9f917020a69133a9c2bd394824e))
- **ui:** Carry morph text through turns, flips and shadowed bodies ([ca0a94a](https://github.com/ChristopherVR/ooxml/commit/ca0a94a1192c6090328033a90d604c8c08029e95))
- **ui:** Open a paragraph's space before above it, added to the gap ([4ae8432](https://github.com/ChristopherVR/ooxml/commit/4ae843293f58b9784bc405defdd85f40f81b580a))
- **ui:** Place lines where PowerPoint puts them in non-single spacing ([26912ba](https://github.com/ChristopherVR/ooxml/commit/26912bab73a781a3988b05682dae4ae8c7f113b0))
- **ui:** Carry justified doubled spaces and anchorCtr text in pieces ([965999d](https://github.com/ChristopherVR/ooxml/commit/965999d17838a297433fdc47998e1e43069dba7b))
- **ui:** Close the seam between abutting filled rectangles ([cb2c28b](https://github.com/ChristopherVR/ooxml/commit/cb2c28bc2f1ed4add420ae3fa7541a1d40521a27))
- **ui:** Trace compound line strands along the outline at office widths ([82dc5d5](https://github.com/ChristopherVR/ooxml/commit/82dc5d58139b59793950d50cba969c84d9f52aee))
- **ui:** Paint flipped text as PowerPoint does in every binding ([612df39](https://github.com/ChristopherVR/ooxml/commit/612df398bb255f03609ec642f420e3be2eda0083))
- **ui:** Carry morph text through a vertical flip as a half turn ([1319ce3](https://github.com/ChristopherVR/ooxml/commit/1319ce32afcb2f6272ebf90975327be5399683b8))
- **ui:** Lay carried morph text on its shifted baseline ([7bdad3b](https://github.com/ChristopherVR/ooxml/commit/7bdad3b9af8aff2d1558e0b0a07611aabcf0cf6e))

### Performance

- **ui:** Look up connected documents without reading every document ([badb06f](https://github.com/ChristopherVR/ooxml/commit/badb06f0f35f575bd988bf44815195a231be7e39))
- **ui:** Keep recoloured pictures cached and encode them once ([cedc1ed](https://github.com/ChristopherVR/ooxml/commit/cedc1ed08023bc1ea3770cd8d19c3956cdd7d106))

### Refactor

- **ui:** Split the cloud files browser templates from its state ([c32f49e](https://github.com/ChristopherVR/ooxml/commit/c32f49e67678cddc75b5adc6cd0025f5d0f3eafd))
- **ui:** Use the shared places element in word, excel and visio file open ([2890bea](https://github.com/ChristopherVR/ooxml/commit/2890beab8bb4ef120170a15bf4dcececef6f8c2c))
- **pptx:** Use the shared places element in file open ([ea85028](https://github.com/ChristopherVR/ooxml/commit/ea850283ae8a3720ee7bf3ee4ef71981af5f43c8))
- **ui:** Pick each transition layer's template in one helper ([1092c0a](https://github.com/ChristopherVR/ooxml/commit/1092c0ae10bedd5339e2207882133129166e3b62))

### Testing

- **ui:** Keep the dialog test helpers lint clean ([de583e2](https://github.com/ChristopherVR/ooxml/commit/de583e289dcf98a42b04503ff11818bc0358e9ab))
- Fix lint, locale section and visio docs checks on main ([fb5ba8e](https://github.com/ChristopherVR/ooxml/commit/fb5ba8ebb0346ef957e349b95c43fa187c1b08e0))
- **ui:** Pin the morph text twin pass ahead of the shape id pass ([901dce6](https://github.com/ChristopherVR/ooxml/commit/901dce60ea32c36114ee1443a9d760b54b28aca1))
- **ui:** Guard issue 141 morph plans on an anonymised deck fixture ([ea02fbe](https://github.com/ChristopherVR/ooxml/commit/ea02fbef1ec225a9ddbd28da53d9afb483ea631a))
- **ui:** Keep the issue 141 morph fixture out of published types ([6cf28d7](https://github.com/ChristopherVR/ooxml/commit/6cf28d7295e28a652b320ef307d29444e8862e70))

### Styling

- **ui:** Drop unused cloud provider declarations in pptx cloud open ([8c2ce83](https://github.com/ChristopherVR/ooxml/commit/8c2ce836c7ac5c531e77c9e3d153b689f667d945))

## [1.40.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.40.0) - 2026-11-04

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))
- **embedding:** Support custom storage providers and merge policies ([ea0dfc7](https://github.com/ChristopherVR/ooxml/commit/ea0dfc79cf08e11d9c9b3ffb52afa9b1b542bc13))

### Bug Fixes

- **ui:** Name onedrive compatibility exports for tree shaking ([b9b7727](https://github.com/ChristopherVR/ooxml/commit/b9b7727930d1d41ca519290649084d8bef9c62e8))

## [1.39.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.39.2) - 2026-11-03

### Bug Fixes

- **pptx:** Retain paint ownership for held animation frames ([#241](https://github.com/ChristopherVR/ooxml/issues/241)) ([1801c7d](https://github.com/ChristopherVR/ooxml/commit/1801c7d4bd5f2ba54e72a3c137f9bc53c383253e))

### Styling

- **ui:** Apply updated formatter to color dialog ([0883f83](https://github.com/ChristopherVR/ooxml/commit/0883f83174792ad62d0897ed98b51085e5d593d2))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))
- **deps:** Merge development dependency updates ([#237](https://github.com/ChristopherVR/ooxml/issues/237)) ([448c68d](https://github.com/ChristopherVR/ooxml/commit/448c68db3783efcd646de6258e59f28a971c2170))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group with 7 updates ([e6e7a5e](https://github.com/ChristopherVR/ooxml/commit/e6e7a5e8075087159d1df4608212bea6a98b03ad))

## [1.39.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.39.1) - 2026-10-31

### Testing

- **ui:** Give viewer mounts timeout headroom and steady two e2e specs ([010fe0a](https://github.com/ChristopherVR/ooxml/commit/010fe0a941530074e9b50ee55b66e713ebf8ba55))

## [1.39.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.39.0) - 2026-10-31

### Features

- **xlsx:** Edit and preserve x14 data validations ([18bfd10](https://github.com/ChristopherVR/ooxml/commit/18bfd104b4873d5ae2de0f36285100ef46a761f1))
- **xlsx:** Edit threaded comment replies with undo ([e6448a5](https://github.com/ChristopherVR/ooxml/commit/e6448a5ffce09bd7f98a8a03d3d24008b3314201))
- **xlsx:** Calculate filterxml with native regression coverage ([3b5f4c7](https://github.com/ChristopherVR/ooxml/commit/3b5f4c74faaa67c76024af81a2773af3bf84f979))
- **visio:** Lay out aligned tabs on centred lines and edit tab stops ([79132f1](https://github.com/ChristopherVR/ooxml/commit/79132f1fc64763858de95659e580b9c5480191f9))
- **visio:** Office rotation gallery, profile-lit bevels, projected content ([8248062](https://github.com/ChristopherVR/ooxml/commit/824806234dfa940f5deb896f2cb5584980d67244))
- **visio:** Write data graphics as callout instances of a data graphic master ([a407aa8](https://github.com/ChristopherVR/ooxml/commit/a407aa8c121ffe1d9675858779ac697b7a20766f))

### Bug Fixes

- **xlsx:** Persist active sheets and selections on save ([0a8f5d7](https://github.com/ChristopherVR/ooxml/commit/0a8f5d79bb319daa1325dd240cfe5f93bd7caba3))
- **xlsx:** Preserve threaded comment metadata through edits ([fb33d49](https://github.com/ChristopherVR/ooxml/commit/fb33d4940b38c6f970664b7dc35b5be98db36a5e))
- **visio:** Retry failed template thumbnail renders ([d28af32](https://github.com/ChristopherVR/ooxml/commit/d28af32a0773b9a6c985baa331d64c636f9fab6d))
- **visio:** Commit inline size fields on enter ([a408ffb](https://github.com/ChristopherVR/ooxml/commit/a408ffb26f74babea78f5627262ff11e2816fd3b))

### Documentation

- **xlsx:** Identify unsupported external formula services ([6eb4449](https://github.com/ChristopherVR/ooxml/commit/6eb44491f83d0b7cf13f5907eebe8b35249bcc18))

### Testing

- **xlsx:** Check dialog translations across shared dictionaries ([52baa33](https://github.com/ChristopherVR/ooxml/commit/52baa33da392fb530d08b6d704aeace7207994d5))
- **docx:** Verify native reply anchors in editor history ([425aee5](https://github.com/ChristopherVR/ooxml/commit/425aee59614c73a7872f323463081093942e2b64))

### Chores

- Merge latest parity updates from main ([d35e2b8](https://github.com/ChristopherVR/ooxml/commit/d35e2b809a9942e0f66e78b3c30633d6ba485a2d))
- Merge latest main before parity verification ([0ab8402](https://github.com/ChristopherVR/ooxml/commit/0ab8402cba38fa2cca07746dced32b36e73804f8))

## [1.38.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.38.0) - 2026-10-31

### Features

- **visio:** Data visualizer connector labels and id-keeping refresh ([f82b7c2](https://github.com/ChristopherVR/ooxml/commit/f82b7c230327ae38a7995b2f02c11f67cb4321d6))
- **visio:** Draw perspective, extrusion, contour and themed bevels ([5c3b3f4](https://github.com/ChristopherVR/ooxml/commit/5c3b3f4d0a6845053204bf724adbfcfa86616ea3))

### Bug Fixes

- **ui:** Align visio locale terms with Office and within each locale ([72036a0](https://github.com/ChristopherVR/ooxml/commit/72036a0e94726388399315f05f95823fe138c58f))

## [1.37.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.37.0) - 2026-10-30

### Features

- **visio:** Translate the File backstage with the ribbon dictionaries ([fc13243](https://github.com/ChristopherVR/ooxml/commit/fc13243b3373b79311a2f459225782e805158e16))
- **visio:** Flate-compress embedded PDF streams ([e6fa351](https://github.com/ChristopherVR/ooxml/commit/e6fa3512a86d86ecb88768b392996914d8591a17))
- **visio:** Add bevel and 3-D rotation presets with approximate drawing ([875226c](https://github.com/ChristopherVR/ooxml/commit/875226cd1d9e330008ffc9b47f5530ceffca156d))
- **visio:** Edit lanes of charts Visio built, vertical starter, lane membership ([3eaf193](https://github.com/ChristopherVR/ooxml/commit/3eaf193906f20b4ba976382ef556b878b03105eb))
- **visio:** Add Data Visualizer, graphic fields and advanced graphics ([9f19f73](https://github.com/ChristopherVR/ooxml/commit/9f19f73bee4dc22e2940cf21a72b80fec4c60556))
- **visio:** Add control handles, shape actions and tab stops ([2b9f183](https://github.com/ChristopherVR/ooxml/commit/2b9f1831e89ae12844f4082076c13956bf15d321))
- **visio:** Write org charts with Visio's Belt masters and import them ([5872254](https://github.com/ChristopherVR/ooxml/commit/5872254aa72c78930efd3bb143b3823a3facc588))

### Testing

- **visio:** Type the control handle edit mock with its edits argument ([cb7612f](https://github.com/ChristopherVR/ooxml/commit/cb7612f528d1469a329b74a9b2dd2c4401ffd282))

## [1.36.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.36.0) - 2026-10-30

### Features

- **visio:** Keep proportions on corner handles and with shift ([9de0a3d](https://github.com/ChristopherVR/ooxml/commit/9de0a3d6e9a7d7deb9fb67e239c74d00db064991))
- **visio:** Apply theme colours separately from Design > Variants > More ([e9e1144](https://github.com/ChristopherVR/ooxml/commit/e9e114426b99ae23d6293872959b53509b1b0d5b))
- **visio:** Add a New-drawing template gallery ([dd7ea20](https://github.com/ChristopherVR/ooxml/commit/dd7ea200977a83f90e9d0f77c1a4812e9346173a))
- **visio:** Add the contextual shape format tab ([5544516](https://github.com/ChristopherVR/ooxml/commit/5544516dc80f0b54de2869cf7bf3b5d60e3c4d23))
- **visio:** Drag page tabs to reorder pages ([cb6726c](https://github.com/ChristopherVR/ooxml/commit/cb6726c846d7e5468b8437b6a4d5729b07596a46))
- **visio:** Open and edit vsdm, vstx, vstm and vssm packages ([53054e9](https://github.com/ChristopherVR/ooxml/commit/53054e9fe3cc465ddbb50a6a40e0026f6a884a55))
- **docx:** Name and save an opened .doc as .docx in the editor ([ac29dc4](https://github.com/ChristopherVR/ooxml/commit/ac29dc49f2762ea480a3d0655a4fe0d63325b752))
- **visio:** Add Picture Format, Container Format and Chart Design tabs ([3e7033b](https://github.com/ChristopherVR/ooxml/commit/3e7033b0a01691594d77e2e91fd55ae82871218c))
- **visio:** Export vector PDF pages with selectable text ([306e6b7](https://github.com/ChristopherVR/ooxml/commit/306e6b7c0842d8877d35b3fd7aef101385e6362b))
- **visio:** Apply theme fonts, effects and connectors separately ([aae09b5](https://github.com/ChristopherVR/ooxml/commit/aae09b5a74a214ddb93ced67ddc8648ea92ac2e5))
- **visio:** Add the Cross-Functional Flowchart contextual tab ([2cc81c1](https://github.com/ChristopherVR/ooxml/commit/2cc81c1cb72c345f5554fdc9ebe1492bc23e9b18))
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
- **pptx:** Add custom show editing operations and manage_custom_shows tool ([2dce987](https://github.com/ChristopherVR/ooxml/commit/2dce987baa2feb12c3fd319953153a9d85d76f57))
- **pptx:** Add the Custom Shows dialog and write valid custom show ids ([5e4aca6](https://github.com/ChristopherVR/ooxml/commit/5e4aca69a8ca52e249492cd908dba239104538f3))
- **visio:** Add org chart position data, Org Chart tab and template thumbnails ([12240ba](https://github.com/ChristopherVR/ooxml/commit/12240baf20246a80c0a6fa432fb12bb47a3b9f2d))
- **visio:** Save data connections and primary keys, refresh by key ([d5d968a](https://github.com/ChristopherVR/ooxml/commit/d5d968ae88bcec5519d2d5b7c49a6f7b45bf831d))
- **visio:** Snap resize to shapes and guides, add Ctrl centre resize and embellishment ([88e5959](https://github.com/ChristopherVR/ooxml/commit/88e5959e90cc89e274a1af65ae7e1a7706a49701))
- **visio:** Add PDF page range, gradients, shadows and embedded fonts ([f4cec01](https://github.com/ChristopherVR/ooxml/commit/f4cec01b5923e37e6b0bbdc9fab66adaa0339da6))
- **visio:** Add picture adjust, crop and container options ([67c93ae](https://github.com/ChristopherVR/ooxml/commit/67c93ae3ea5737cb51691575fe9b2088d3fee105))
- **visio:** Write cross-functional flowcharts in Visio's list structure ([155a625](https://github.com/ChristopherVR/ooxml/commit/155a6259e770f3952ef37c84ca0f940ace632aba))

### Bug Fixes

- **ui:** List the tab strip reorderable attribute in the manifest ([33140cb](https://github.com/ChristopherVR/ooxml/commit/33140cb8e50c26ea8cf2fd8e5f1b6a4a05b01bb9))
- **docx:** Keep saving a legacy .doc as .doc and add saveDocx ([2e91700](https://github.com/ChristopherVR/ooxml/commit/2e91700191d72b0116def67da6a328b7344b99f8))
- **docx:** Save a copy as docx through the session save ([7be91e5](https://github.com/ChristopherVR/ooxml/commit/7be91e5658703dee862d5af95a0936d6c092e422))
- **visio:** Keep corner handles proportional and scale selections from the centre ([8df7e8e](https://github.com/ChristopherVR/ooxml/commit/8df7e8ea470e84858ab0ab62e93e250ed1e82cb6))
- **docx:** Give the picture bullet file input its own class and label ([139edd9](https://github.com/ChristopherVR/ooxml/commit/139edd98a42a9f7e4acc959aff50ba83a2fde56c))

### Testing

- **xlsx:** Type the sort dialog results in its tests ([8921fb3](https://github.com/ChristopherVR/ooxml/commit/8921fb3bc0c6109a4abdc48d122ab79d292a8651))

## [1.35.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.35.0) - 2026-10-30

### Features

- **drawingml:** Share rich picture effects and tiled fills ([3df41df](https://github.com/ChristopherVR/ooxml/commit/3df41df34f80c851ce45044cd01edd9c1afdf238))
- **chart:** Share cached region map geometry and rendering ([53531e8](https://github.com/ChristopherVR/ooxml/commit/53531e817fbef4ebe1e013ff95e048828949882d))
- **visio:** Admit and edit embedded extended charts ([8bb71c7](https://github.com/ChristopherVR/ooxml/commit/8bb71c7be4dfaa23c14fc625bb74b1ea057cd6de))
- **xlsx:** Split text to columns at fixed-width break positions ([d7fdac5](https://github.com/ChristopherVR/ooxml/commit/d7fdac5f9c0dc6be227e2faaa2fdc648048cafa6))
- **chart:** Draw 3-D charts in the core painter ([a31f208](https://github.com/ChristopherVR/ooxml/commit/a31f20802bff07e945ca76495de22b57609c7d39))
- **visio:** Keep container membership in Visio form and maintain it on edits ([db4d741](https://github.com/ChristopherVR/ooxml/commit/db4d741c3046ad397d16071e9cc4bd24f7e94403))
- **xlsx:** AutoFilter drop-down with custom, top 10, dynamic and colour criteria ([27cba8b](https://github.com/ChristopherVR/ooxml/commit/27cba8b2a7e7f39638eb0a52cf162cf25672691e))

### Bug Fixes

- **xlsx:** List the current gaps in the Feature Status dialog ([f00da37](https://github.com/ChristopherVR/ooxml/commit/f00da37289ffc4130ac18ee23503f5ea2302774f))
- **chart:** Match native funnel bar spacing ([cdaacaa](https://github.com/ChristopherVR/ooxml/commit/cdaacaa9e810619163ece773f164b2d2d98eb1a2))
- **drawingml:** Match native cropped tile periods ([431a055](https://github.com/ChristopherVR/ooxml/commit/431a0557eb661ddb20a30b76c917fb74a26d4095))
- **chart:** Align map paint and sparse values with native source ([5a5aaf9](https://github.com/ChristopherVR/ooxml/commit/5a5aaf9252243bebe006d5ea968630511fab4013))
- **diagram:** Preserve picture layout roles colors and frame extent ([f31dbb9](https://github.com/ChristopherVR/ooxml/commit/f31dbb9096793368d090f46f5fe00f222785b89d))
- **chart:** Honor native map labels and formatting defaults ([b5e8607](https://github.com/ChristopherVR/ooxml/commit/b5e8607cd0fed412d15df0124611edf057751f11))
- **diagram:** Bind native picture fills to presentation roles ([f1ebce2](https://github.com/ChristopherVR/ooxml/commit/f1ebce269c8f98258ff8b28c26e19c501ebb020e))
- **ui:** Paint cropped smartart pictures across pptx bindings ([7b68314](https://github.com/ChristopherVR/ooxml/commit/7b6831401d095e4b4d3164d96baa48d7872e6da3))
- **drawingml:** Match native picture effect semantics ([335f911](https://github.com/ChristopherVR/ooxml/commit/335f9113a26ae7f2836314cfd41bf78430e331bd))
- **pptx:** Label approximate map geometry explicitly ([c629ddd](https://github.com/ChristopherVR/ooxml/commit/c629ddd29550944298ecde14e721489476e1b230))
- **pptx:** Preserve compact map source index contracts ([4fbf5a0](https://github.com/ChristopherVR/ooxml/commit/4fbf5a0832418fb97dc9e130287eeb93958207b1))
- **pptx:** Anchor the map approximation notice ([fca8b25](https://github.com/ChristopherVR/ooxml/commit/fca8b25c34668c142ccb35c9bed04495af8a1587))
- **drawingml:** Blur pictures at native source pixel scale ([d98c333](https://github.com/ChristopherVR/ooxml/commit/d98c333820e6390325beb1b166ce2323b4b1ce5f))
- **ui:** Refresh smartart pictures after asynchronous pixel paint ([fb87fa9](https://github.com/ChristopherVR/ooxml/commit/fb87fa9f1ef5c2724ed12c2b8e8d12861b0f0511))
- **ui:** Ignore obsolete asynchronous smartart picture results ([901e1b4](https://github.com/ChristopherVR/ooxml/commit/901e1b41a42c951df5de9957a4562f96a69dca51))
- **visio:** Target the displayed extended chart part ([fd34b31](https://github.com/ChristopherVR/ooxml/commit/fd34b31c59755fc245e9a8f1a6aa2fdd55f4f9eb))
- **pptx:** Report approximate maps without untranslated captions ([ed909f5](https://github.com/ChristopherVR/ooxml/commit/ed909f5c9cd365eed7779da43dc8d78d402b24af))
- **xlsx:** Drop unused filter imports ([14ccbbd](https://github.com/ChristopherVR/ooxml/commit/14ccbbd0b69f7dc7c72ca268d42bb136d2c4c06a))
- **xlsx:** Refresh the public surface snapshot and menu typing ([ca2cd5d](https://github.com/ChristopherVR/ooxml/commit/ca2cd5d1b812233a738bf9d76dc00082e244d45a))
- **xlsx:** Keep filter submenus open when their parent is clicked ([105eb00](https://github.com/ChristopherVR/ooxml/commit/105eb0017af1d297b99c5779ddbe853bf5e0e006))
- **pptx:** Keep SmartArt shapes, pictures and captions through text pane edits ([9cc6fbf](https://github.com/ChristopherVR/ooxml/commit/9cc6fbfa07785555bf8e8e67ee5d895404c2c730))

### Testing

- **drawingml:** Extend native picture effect controls ([6e3ef0d](https://github.com/ChristopherVR/ooxml/commit/6e3ef0d06099704166ba0803d3efced5af519771))
- **ui:** Compare shared renderers with native office captures ([8bf9556](https://github.com/ChristopherVR/ooxml/commit/8bf955623369ed0de740d1a746a250489fb49bf6))
- **pptx:** Record native funnel and map rendering corrections ([e9dfb7d](https://github.com/ChristopherVR/ooxml/commit/e9dfb7d042a4098638609bc311e0d036b1cb3188))
- **ui:** Use neutral picture effect values in async regression ([44db838](https://github.com/ChristopherVR/ooxml/commit/44db838c6ef464ac7f89a9ec6610fbd65f4e123b))
- **ui:** Finalize native map evidence and integration fixtures ([b2567c3](https://github.com/ChristopherVR/ooxml/commit/b2567c370893bab1db304a79682797d0ad6f9931))
- **chart:** Finish the SmartArt picture and cached-map browser specs ([e91327e](https://github.com/ChristopherVR/ooxml/commit/e91327e4cbe8aff98700f120c565f138c16368f7))

### Styling

- **visio:** Format parity ledger and drop an unused test variable ([795b138](https://github.com/ChristopherVR/ooxml/commit/795b1388eff0a701caf57df9413aaf85b9132bc6))

## [1.34.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.34.0) - 2026-10-29

### Features

- **teams:** One status per person across tabs, and busy during meetings ([#233](https://github.com/ChristopherVR/ooxml/issues/233)) ([119432c](https://github.com/ChristopherVR/ooxml/commit/119432c9bfb11e079e0372ff0f4e95d8ebfbbb6f))

## [1.33.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.33.0) - 2026-10-29

### Features

- **docx:** Stamp the last-modified time when a host asks on save ([8fd056a](https://github.com/ChristopherVR/ooxml/commit/8fd056a79271bb55195cd0f500da876e59a83393))
- **docx:** Save edits to the formatting of existing paragraph styles ([4716ef0](https://github.com/ChristopherVR/ooxml/commit/4716ef0dcbcdb50b47b3823b703a7231630538e4))
- **teams:** Lock the app when the workspace schema is newer ([0ef86c8](https://github.com/ChristopherVR/ooxml/commit/0ef86c8ad19a77ef3d277a9273fc531ebac0c0d2))
- **xlsx:** Add forecast sheet ([cacb63e](https://github.com/ChristopherVR/ooxml/commit/cacb63e5e7ba8e3e42ecd2af5045a636eedfd41b))
- **teams:** Offer moderation in the app and back off on refusals ([0801ef2](https://github.com/ChristopherVR/ooxml/commit/0801ef2f68dc98e0b30a04687708b6bfdd5bf549))
- **docx:** Stamp the host review author as the last modifier on save ([fa39dbe](https://github.com/ChristopherVR/ooxml/commit/fa39dbe0e4d60fd6cb56f64a02dedba59678292a))
- **ui:** Merge, split and edit rows and columns of merged tables ([2dadb31](https://github.com/ChristopherVR/ooxml/commit/2dadb312c052ade9a0be0e55b688df3e821daab1))
- **xlsx:** Draw worksheet shapes and form controls ([656762d](https://github.com/ChristopherVR/ooxml/commit/656762d445d8516c5415ceaa0a6036e194d603f5))
- **xlsx:** Show header pictures, offsets and theme colours in print ([47fb4bd](https://github.com/ChristopherVR/ooxml/commit/47fb4bdef22f45959d68473248b31ed779a92d6b))
- **xlsx:** Add scenario summary and merge ([58d9b07](https://github.com/ChristopherVR/ooxml/commit/58d9b074d052a1f2a82e36ca700b785057ba48a7))
- **xlsx:** Add custom views ([671a7a9](https://github.com/ChristopherVR/ooxml/commit/671a7a965bc1bf5d877b0f89a2f3679c2ca86a69))
- **xlsx:** Group and ungroup sparklines ([4bbd9f8](https://github.com/ChristopherVR/ooxml/commit/4bbd9f8ca19b9570fc8ff11b0347164526f46926))
- **xlsx:** Copy multi-area selections and lift the paste tile cap ([d60224f](https://github.com/ChristopherVR/ooxml/commit/d60224f1684f8af78848ca6372b29c05f6c6830d))
- **xlsx:** Paste into multi-area selections and refuse multi-area cut ([15061b1](https://github.com/ChristopherVR/ooxml/commit/15061b1dec4903a861fc1ef700247d3fda9ae50b))

### Bug Fixes

- **ui:** Allow a table row covered by vertical merges ([c95178b](https://github.com/ChristopherVR/ooxml/commit/c95178b7fce1574dc16dd3540c7a8c18c26cb898))
- **xlsx:** Activate the new sheet after forecast and scenario summary ([2132fd7](https://github.com/ChristopherVR/ooxml/commit/2132fd79c14921b8555a2f4251e142654bc7b05d))
- **docx:** Size merged table rows and spaces like Word ([853787f](https://github.com/ChristopherVR/ooxml/commit/853787f8c59c6be78313ba1c8caf464f1d13501d))

### Testing

- **teams:** Cover moderator actions in the mounted app ([f2fef2f](https://github.com/ChristopherVR/ooxml/commit/f2fef2fb16a73ca7321647438ce4390e77321fd8))
- **ui:** Expect merge and split in the table context menu ([91bc2de](https://github.com/ChristopherVR/ooxml/commit/91bc2dec8a926702371d89804a41d79a87d6d317))

### Styling

- Drop unused visio imports and format merged files ([41d4e2a](https://github.com/ChristopherVR/ooxml/commit/41d4e2a2bbd5b84e9c3a66e66dc6923772b93bbc))

### Chores

- **ui:** Regenerate the custom elements manifest ([0818fcb](https://github.com/ChristopherVR/ooxml/commit/0818fcba41fd1a4b9535b64c81f015cf56ef07ff))

## [1.32.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.32.0) - 2026-10-28

### Features

- **pptx:** Add opt-in whole-list conversion with listConversionScope ([#229](https://github.com/ChristopherVR/ooxml/issues/229)) ([bf7be3e](https://github.com/ChristopherVR/ooxml/commit/bf7be3e5cedd7ff9ed9e6cc62b0bd5be7ec363c4))

### Bug Fixes

- **pptx:** Stretch textPlain WordArt to fill its shape ([#226](https://github.com/ChristopherVR/ooxml/issues/226)) ([120d3ce](https://github.com/ChristopherVR/ooxml/commit/120d3ce4e4e4dd8c5830902230fabb5e2c8dcfe7))

## [1.31.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.31.0) - 2026-10-28

### Features

- **pptx:** Expose the slide thumbnail rail as a building block in every binding ([#228](https://github.com/ChristopherVR/ooxml/issues/228)) ([2b77f02](https://github.com/ChristopherVR/ooxml/commit/2b77f026e1e26e6a5fe3c52f275608f39bc0ea8e))
- **text:** Share font selection with word script layout ([59ad0a2](https://github.com/ChristopherVR/ooxml/commit/59ad0a2e8249d3ffc9be34c2c9e6f9ffe8b3b07a))
- **chart:** Share manual plot layout across chart painters ([18b79c0](https://github.com/ChristopherVR/ooxml/commit/18b79c04bb1d2aa914630453413d995d0bb54922))
- **chart:** Share smooth series paths and authored strokes ([7329e5c](https://github.com/ChristopherVR/ooxml/commit/7329e5cbb546a041c0e67417fbe84e9d3dc415a2))
- **chart:** Share point label offsets and pie leader lines ([861f78f](https://github.com/ChristopherVR/ooxml/commit/861f78f5d9ba0fa93ed6e85ddfc209fd2bf828ca))
- **drawingml:** Render guide-driven custom shapes in word ([81558e6](https://github.com/ChristopherVR/ooxml/commit/81558e6fcfdb2a64ced22661410cbdfba954cea2))
- **drawingml:** Share picture crop with excel ([f093c0f](https://github.com/ChristopherVR/ooxml/commit/f093c0f6d1c2ea96736613990e870143d770774e))
- **ui:** Share live colour transactions with excel fill previews ([6a3415b](https://github.com/ChristopherVR/ooxml/commit/6a3415b97f754476641fdb51b45b4ccf462c9ebc))
- **chart:** Share calendar date axis rendering ([474de5c](https://github.com/ChristopherVR/ooxml/commit/474de5c4f2418ee7b67ec34a5e08c8eefa4bb992))
- **chart:** Share chart data table layout and rendering ([09fbdf1](https://github.com/ChristopherVR/ooxml/commit/09fbdf1ec8016b376b67053d8a5575fc3d1ef145))
- **drawingml:** Share ordered picture effects with excel ([b669575](https://github.com/ChristopherVR/ooxml/commit/b669575a041ab25169a7c83757075fe9dffe390a))
- **chart:** Share funnel geometry and neutral rendering ([28f6ce3](https://github.com/ChristopherVR/ooxml/commit/28f6ce302fa5791a11819209d6501e97e971b80b))
- **chart:** Share box distributions and neutral rendering ([6390e30](https://github.com/ChristopherVR/ooxml/commit/6390e30ac6994e6891f8324e4264949f66e0a0a0))
- **diagram:** Paint cached pictures in word and excel ([f254d51](https://github.com/ChristopherVR/ooxml/commit/f254d51eeed81279dd9f971cb7ac496364738ec2))
- **ui:** Expose shared preview and recovery helpers ([af92a87](https://github.com/ChristopherVR/ooxml/commit/af92a87969118bef3f07a1a37412992dad4f652f))
- **drawingml:** Share source-backed text body 3d codecs ([bcf2a0a](https://github.com/ChristopherVR/ooxml/commit/bcf2a0a491c6e4dc4e5fd4f5b615f3673285cadf))
- **pptx:** Add an /ai entry and createAiAssistant to every binding ([#219](https://github.com/ChristopherVR/ooxml/issues/219)) ([ecd4d43](https://github.com/ChristopherVR/ooxml/commit/ecd4d43acfc0133c2f9c1e3320f366244ba3bba3))
- **visio:** Improve selection dragging and resizing ([60cf8dd](https://github.com/ChristopherVR/ooxml/commit/60cf8dd9c547f16e114b98ae01fed0968aca5866))

### Bug Fixes

- **pptx:** Scope collaboration undo to the local participant ([55b8bad](https://github.com/ChristopherVR/ooxml/commit/55b8badcf0ec06a7294debff8deff844dcfafb62))
- **pptx:** Autocorrect only the text typed in this edit ([0e5a85e](https://github.com/ChristopherVR/ooxml/commit/0e5a85e496e0d53e36c00e6fdfd5dd3749337d8a))
- **ui:** Order visio recovery cleanup after pending writes ([2fc797e](https://github.com/ChristopherVR/ooxml/commit/2fc797ecb87e72e6fcfe2f72aba50b7eede55646))
- **ui:** Preserve injected recovery timer receivers ([2ca6ec8](https://github.com/ChristopherVR/ooxml/commit/2ca6ec8db4ee0c783bc44abc647e233430a6b19c))
- **drawingml:** Bound picture luminance and report extensions ([a36e847](https://github.com/ChristopherVR/ooxml/commit/a36e84725c483815ae7508872dd4d89c5a8375b2))
- **ui:** Preserve the custom font registration result contract ([2b4876c](https://github.com/ChristopherVR/ooxml/commit/2b4876c5a02cb11e598cf84ccf921c1d870a22a9))
- **chart:** Retain table names and exclude hidden box series ([292dc25](https://github.com/ChristopherVR/ooxml/commit/292dc25c22544d9179d5c0fd31327a3d0aafb462))
- **chart:** Match native funnel label and box mean defaults ([06bbf26](https://github.com/ChristopherVR/ooxml/commit/06bbf26e496f00270eca67472087454496217cc1))
- **drawingml:** Preserve anchors and guard text 3d edits ([617a029](https://github.com/ChristopherVR/ooxml/commit/617a02979d5cdae5e3818afd8fb79af367de25eb))
- **ui:** Refresh SmartArt picture resolver manifest ([94ff626](https://github.com/ChristopherVR/ooxml/commit/94ff626417a988f4caf76c897182b10e1a47b6bc))

### Refactor

- **ui:** Share font catalogues and browser font services ([0b08f74](https://github.com/ChristopherVR/ooxml/commit/0b08f74eaa4c5bb763ec90f0708d8ea6f62368f8))
- **ui:** Share modal command sessions in word and excel ([b90ad2d](https://github.com/ChristopherVR/ooxml/commit/b90ad2d9b33d4c3df44b286e2922a70273ff0b0b))
- **ui:** Share recovery scheduling across powerpoint and visio ([96d0ab2](https://github.com/ChristopherVR/ooxml/commit/96d0ab2e77c41447ef5ca3aacc15f1e0d36ad5f2))
- **opc:** Share hyperlink policy with explicit host protocols ([5f8ac72](https://github.com/ChristopherVR/ooxml/commit/5f8ac72edbe4fff4d2fa303ed3ce8a471762bd12))

### Chores

- Integrate current main for reuse verification ([a22d5f5](https://github.com/ChristopherVR/ooxml/commit/a22d5f53406330909d3853ab64a4d850bc3c0ad1))
- Integrate main before shared capability push ([9dc78da](https://github.com/ChristopherVR/ooxml/commit/9dc78da5262a854807b9fc8395f1fd97f71c2eb4))

## [1.30.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.30.0) - 2026-10-28

### Features

- **diagram:** Share interpreted SmartArt previews across products ([f9dd019](https://github.com/ChristopherVR/ooxml/commit/f9dd0197da1871da3178a2d3ee880fe27266f0c0))
- **diagram:** Share SmartArt style and color authoring ([86b43a4](https://github.com/ChristopherVR/ooxml/commit/86b43a497b5effa071b25e73dab91ab4bb18c296))
- **ui:** Edit ChartEx charts in Word and Excel ([35ca2bd](https://github.com/ChristopherVR/ooxml/commit/35ca2bd824525a67220c533b6487b604118526b2))
- **ui:** Expose shared advanced chart format controls ([ad2513b](https://github.com/ChristopherVR/ooxml/commit/ad2513b72b76c554d789dfd96f0a4968d4553eaa))
- **diagram:** Attach generated caches in Word and Excel ([0ba0947](https://github.com/ChristopherVR/ooxml/commit/0ba09477b7c5a6b251dd607d0775feec4655abf0))
- **ui:** Expose shared advanced ChartEx formatting ([1346009](https://github.com/ChristopherVR/ooxml/commit/13460090ee3104f6e2d7cd492c163e5910d965ec))

### Bug Fixes

- **chart:** Preserve source content across chart consumers ([1ce74e9](https://github.com/ChristopherVR/ooxml/commit/1ce74e92f8864a046f3ef756b35bf8568c685c5b))
- **ui:** Localize unsupported chart diagnostics ([ce1c25b](https://github.com/ChristopherVR/ooxml/commit/ce1c25b09a209bde41cfffc7f0104e028f3f15a0))
- **diagram:** Report partial interpreted preview capabilities ([ea9e474](https://github.com/ChristopherVR/ooxml/commit/ea9e4746aa826a00a8bc49ac58852687e62eaf12))
- **pptx:** Morph offstage text size changes and keep run alpha ([75749c0](https://github.com/ChristopherVR/ooxml/commit/75749c0618fe24714d9f086ca7248f9f3e41e729))
- **pptx:** End inline edit on Escape and scope collab undo origin ([1338d38](https://github.com/ChristopherVR/ooxml/commit/1338d388f137f8542ce07dbd61f5b6186a842d41))
- **pptx:** Keep exported text in place when page stylesheets load late ([#227](https://github.com/ChristopherVR/ooxml/issues/227)) ([0b378f4](https://github.com/ChristopherVR/ooxml/commit/0b378f4e3c709c57e96a63394155c7e6467b4cfa))
- **pptx:** Converge when two clients seed an empty room ([#217](https://github.com/ChristopherVR/ooxml/issues/217)) ([ee06f53](https://github.com/ChristopherVR/ooxml/commit/ee06f5389a9f277704640e4efaa567b3d5718507))

## [1.29.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.29.1) - 2026-10-26

### Bug Fixes

- **angular:** Load the assistant runtime on demand ([ededbfe](https://github.com/ChristopherVR/ooxml/commit/ededbfe953532628ace701c2be19310212509d1d))

## [1.29.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.29.0) - 2026-10-26

### Features

- **ui:** Add a lightweight pptx AI host entry ([#210](https://github.com/ChristopherVR/ooxml/issues/210)) ([d47a350](https://github.com/ChristopherVR/ooxml/commit/d47a350083895e3c07294eb2b6e8819102ee8599))
- **pptx:** Let hosts bound deck loads with limits ([#216](https://github.com/ChristopherVR/ooxml/issues/216)) ([58a5540](https://github.com/ChristopherVR/ooxml/commit/58a5540075982935d91cbc9c97a5c5d66359a180))
- **pptx:** Decode embedded fonts on first use ([#209](https://github.com/ChristopherVR/ooxml/issues/209)) ([a1c313a](https://github.com/ChristopherVR/ooxml/commit/a1c313ab23421786f632f95927735a7c2e89bbb1))

### Performance

- **pptx:** Load the outline font parser on demand ([#208](https://github.com/ChristopherVR/ooxml/issues/208)) ([7b930b3](https://github.com/ChristopherVR/ooxml/commit/7b930b3fc57bcb2ff1047bed1c6a25bb6484127c))

### Dependencies

- **deps:** Bump production minor and patch dependencies ([#213](https://github.com/ChristopherVR/ooxml/issues/213)) ([3cfdd01](https://github.com/ChristopherVR/ooxml/commit/3cfdd016aa61cacb0540491c5ab13974e32f8e1e))

### Chores

- **deps-dev:** Bump development minor and patch dependencies ([#215](https://github.com/ChristopherVR/ooxml/issues/215)) ([a445b3e](https://github.com/ChristopherVR/ooxml/commit/a445b3e3cc2191341063c799768c5aad13981751))

## [1.28.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.28.1) - 2026-10-26

### Bug Fixes

- **pptx:** Keep comment @-mentions on their text through edits, trims and saves ([#206](https://github.com/ChristopherVR/ooxml/issues/206)) ([09a420f](https://github.com/ChristopherVR/ooxml/commit/09a420fb44364fff04df9aa5550684519bec02cd))

## [1.28.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.28.0) - 2026-10-25

### Features

- **pptx:** Let hosts block external content with allowExternalContent ([#201](https://github.com/ChristopherVR/ooxml/issues/201)) ([903c8e2](https://github.com/ChristopherVR/ooxml/commit/903c8e201dbd36252a5e82a388dcb59e30f3afc4))

## [1.27.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.27.1) - 2026-10-25

### Bug Fixes

- **pptx:** Preview colour drags as one undo step ([#203](https://github.com/ChristopherVR/ooxml/issues/203)) ([27cc512](https://github.com/ChristopherVR/ooxml/commit/27cc5126cee1c351069e8eb7c2dafe4a0d7806a1))

### Refactor

- **ui:** Run pptx find and replace on one shared session ([#202](https://github.com/ChristopherVR/ooxml/issues/202)) ([61ff51e](https://github.com/ChristopherVR/ooxml/commit/61ff51e2710edad14212132b475652b27bb05d43))

## [1.27.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.27.0) - 2026-10-25

### Features

- **ui:** Describe the pptx text effects as shared field descriptors ([371ce97](https://github.com/ChristopherVR/ooxml/commit/371ce972368f74d2645500c41ba4ee581777fd55))
- **ui:** Share one print job plan across the powerpoint bindings ([e9e05ba](https://github.com/ChristopherVR/ooxml/commit/e9e05baf890a3dccbbd6df555e35944d7544430a))
- **ui:** Group the shared keyboard shortcut reference ([ab6c1fd](https://github.com/ChristopherVR/ooxml/commit/ab6c1fda0068e213b6753363fb26ed353d713c13))
- **pptx:** Let hosts disable or self-host the Google Fonts fallback ([#200](https://github.com/ChristopherVR/ooxml/issues/200)) ([e5de994](https://github.com/ChristopherVR/ooxml/commit/e5de994b1d976c64f727dbefd35ae640a4563ebf))

### Bug Fixes

- **ui:** Decide what a new slide takes once its layout arrives ([ce051bd](https://github.com/ChristopherVR/ooxml/commit/ce051bd9101627277eaa8602d911aa2b89ec2a30))
- **ui:** Share theme undo records and queue every theme part write ([981d069](https://github.com/ChristopherVR/ooxml/commit/981d069b2421e8d984a051225f532f8d06d55d48))
- **ui:** Share an in-place theme by path switch and its undo ([bcaaa76](https://github.com/ChristopherVR/ooxml/commit/bcaaa7635069c05a7b160a2f85fc90635a97f358))
- **ui:** Undo a theme switch without writing other masters' parts ([5fdf793](https://github.com/ChristopherVR/ooxml/commit/5fdf793d0625b064a289e05df285b8ee2f520058))
- **ui:** Draw a switched master's style references with its new part ([915a3e1](https://github.com/ChristopherVR/ooxml/commit/915a3e1034cc4608f68d315a2e4c89056548b94f))
- **ui:** Undo an Effects pick in the viewer and the saved theme ([b43768c](https://github.com/ChristopherVR/ooxml/commit/b43768ccfb742e6daa1fe143d825cb404f73cd20))
- **ui:** Name what a master command removed and the steps that reach it ([3fb7709](https://github.com/ChristopherVR/ooxml/commit/3fb77093c1285f41f26d844fc9057c1f64fc8af5))

### Refactor

- **ui:** Restore a crossed history theme in one shared call ([9fac9fd](https://github.com/ChristopherVR/ooxml/commit/9fac9fd48b58434883305d08d566ea1c26172d5c))
- **pptx:** Forget a deleted part's undo steps in one shared call ([1b5ddc4](https://github.com/ChristopherVR/ooxml/commit/1b5ddc4517a7b54ecf97baa56cb55f2e574eb802))
- **ui:** Take the text effect field fallbacks from the toggles ([49973d5](https://github.com/ChristopherVR/ooxml/commit/49973d55d48b08ab153c714a7077fef5f0a1f119))
- **ui:** Keep the shortcut group label map private ([1b669d9](https://github.com/ChristopherVR/ooxml/commit/1b669d90c9c7edc9b9dc3079ccdf459983190015))
- **pptx:** Remove react and vue modules nothing imports ([#199](https://github.com/ChristopherVR/ooxml/issues/199)) ([54359ae](https://github.com/ChristopherVR/ooxml/commit/54359ae107d7782c0df857ec31993f089b3775a6))

### Documentation

- **ui:** Say how a binding adopts a slide master view command ([6acbbf5](https://github.com/ChristopherVR/ooxml/commit/6acbbf58e540ab597ab07815a2855e6b2020b34e))

### Testing

- **pptx:** Pin a design fonts pick to the font scheme part ([5555df9](https://github.com/ChristopherVR/ooxml/commit/5555df91ffae18c8025c183d9f98aeefcc4093a2))

### Chores

- **pptx:** Drop the text effect strings nothing reads anymore ([5d28074](https://github.com/ChristopherVR/ooxml/commit/5d2807489dc5b463f38c40dc25ea3b5a8cac0a42))
- **pptx:** Drop two shortcut strings only Vue's old catalog read ([860622c](https://github.com/ChristopherVR/ooxml/commit/860622c74e0d2471a8c019c1c68d10b983e9278d))

## [1.26.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.26.2) - 2026-10-24

### Bug Fixes

- **pptx:** Fill the outer corners of a widened outline clip ([3775336](https://github.com/ChristopherVR/ooxml/commit/377533638d18237cd19b45620e9f2e2cd9317844))
- **pptx:** Match morph text the way powerpoint carries it ([76a2b88](https://github.com/ChristopherVR/ooxml/commit/76a2b8894e82a88e627e90c81003af9709927270))
- **pptx:** Keep outlines whole through morphs and on inset lines ([1440535](https://github.com/ChristopherVR/ooxml/commit/1440535af878fec7512ed72dfc386a49f2c798ee))
- **docx:** Paint page-view shapes without the chart frame's clip ([a07593b](https://github.com/ChristopherVR/ooxml/commit/a07593b5148ba870babdccd493dd8be826cd887a))
- **ui:** Let smartart outlines paint past the drawing's edge ([81f76ce](https://github.com/ChristopherVR/ooxml/commit/81f76ce3832197fa5686a5617dd37a6d09a3b123))
- **pptx:** Stop the fill showing along a widened outline's edge ([52251e3](https://github.com/ChristopherVR/ooxml/commit/52251e39b5e74b0674e19380eee93c963c983a54))

## [1.26.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.26.1) - 2026-10-23

### Bug Fixes

- **pptx:** Apply theme picks in place and keep theme tiles stable ([ecb6385](https://github.com/ChristopherVR/ooxml/commit/ecb6385a8e211b60461f842eb4a88945555796e5))

### Testing

- **ui:** Resolve ooxml-ui/chart-format-locales to source in vitest ([56e8522](https://github.com/ChristopherVR/ooxml/commit/56e8522f0386b6e8487471884ad47130bbacd45f))

## [1.26.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.26.0) - 2026-10-23

### Features

- **ui:** Add the shared chart data sheet element ([0a87377](https://github.com/ChristopherVR/ooxml/commit/0a873776e44afbd9f2c672bafdc42e941cfd3957))
- **ui:** Add headless pptx controllers, key dispatch and ai bridge ([e76abc1](https://github.com/ChristopherVR/ooxml/commit/e76abc1938f9f43cfd138230980bbd3002a042a6))
- **ui:** Add the ooxml-ui/bindings framework binding kit ([519313b](https://github.com/ChristopherVR/ooxml/commit/519313b1cdd6f2fd323e0f8023b38b116025cd1e))
- **ui:** Add shared SmartArt picker and pptx insert dialogs ([85085d9](https://github.com/ChristopherVR/ooxml/commit/85085d9f21e9dc9b54c08d36c8e63f63db0b3f88))
- **ui:** Share one chart Format pane across products ([07f92d9](https://github.com/ChristopherVR/ooxml/commit/07f92d98cc3726aade9c67c9b8c206a804339a0a))
- **xlsx:** Format charts in the shared chart Format pane ([f1b7e30](https://github.com/ChristopherVR/ooxml/commit/f1b7e309b76ee19828f3a83a4f8e5a43851c93a1))
- **ui:** Add the shared pptx autosave and recovery controllers ([318997a](https://github.com/ChristopherVR/ooxml/commit/318997a5984e5479dfc913d7cad7785458329fbb))
- **ui:** Add the shared pptx collaboration provider and session ([56cfc9d](https://github.com/ChristopherVR/ooxml/commit/56cfc9d1d0bb78e8856e76f8fc7265479f4d4814))
- **ui:** Draw the pptx effects inspector from shared field descriptors ([3e5afa8](https://github.com/ChristopherVR/ooxml/commit/3e5afa829164142fd4a97866db24efe861c6db1e))
- **ui:** Draw the pptx line options from shared field descriptors ([6194f50](https://github.com/ChristopherVR/ooxml/commit/6194f509e0715ce9d653a49742402693952cbfee))
- **ui:** Draw the pptx size and position fields from descriptors ([edd890a](https://github.com/ChristopherVR/ooxml/commit/edd890a291dc01af63cfdb8c245b131d298868bc))
- **ui:** Draw the pptx text box options from shared field descriptors ([bf34da5](https://github.com/ChristopherVR/ooxml/commit/bf34da5910f4623e189b0ff7b6ffe37f632dd949))
- **ui:** Insert and edit Word charts on the shared chart elements ([3227a15](https://github.com/ChristopherVR/ooxml/commit/3227a15a57ff0da6c6deb6bcd5511f734281a456))
- **chart:** Share the chart design galleries and add quick layouts ([c95c89a](https://github.com/ChristopherVR/ooxml/commit/c95c89aab3ac5cdd6cdb500e033d0b799533343e))
- **xlsx:** Add chart styles and quick layout to chart design ([a16785a](https://github.com/ChristopherVR/ooxml/commit/a16785aeb35dc33a4476c18589bb8b8287185879))
- **visio:** Edit data and format an inserted chart object ([edbd1eb](https://github.com/ChristopherVR/ooxml/commit/edbd1ebb49bffe107ea5b78c056d709879926ed9))
- **ui:** Add the shared smartart text pane element ([1005bdc](https://github.com/ChristopherVR/ooxml/commit/1005bdc9ab3236bae1fb72ca0e0f283f5deeffc8))
- **ui:** Edit and insert smartart in the word editor ([228f6b3](https://github.com/ChristopherVR/ooxml/commit/228f6b365b1343b53451670c4cc4a97f997ce179))
- **ui:** Count uncommitted inline text as an autosave edit ([555ea92](https://github.com/ChristopherVR/ooxml/commit/555ea92f0a0bc49f8a3d0f852aafda0758ca8276))
- **ui:** Resize Word charts with the shared drawing handle ([0716e69](https://github.com/ChristopherVR/ooxml/commit/0716e6974c133cd3d2851698612ae5b5248b3a0b))
- **ui:** Format Word charts in the shared chart Format pane ([43b01d2](https://github.com/ChristopherVR/ooxml/commit/43b01d219d56c5e1219277da519842da6a449ebb))
- **ui:** Edit and insert smartart in the excel editor ([2f44aae](https://github.com/ChristopherVR/ooxml/commit/2f44aae764c9d1ed0bc8ea8039b23964f8bc724b))
- **ui:** Read the Excel chart Format pane from ChartSpace ([7e7717c](https://github.com/ChristopherVR/ooxml/commit/7e7717ced6b37c0a5661f7b7ca13fc3f70a08dd8))
- **diagram:** Share the outline levels of a diagram's nodes ([d20e8cf](https://github.com/ChristopherVR/ooxml/commit/d20e8cf0bcfe2b9b8c5c6e06f5701adb0ef68673))
- **ui:** Add tools to the shared smartart text pane ([7056ec7](https://github.com/ChristopherVR/ooxml/commit/7056ec72e90c62603bc2fc6e85db07d64c3521a0))
- **ui:** Add the pptx-ui-smartart-text-pane alias ([89dc5f1](https://github.com/ChristopherVR/ooxml/commit/89dc5f16edb98cbab866132f7de9548562cd0d4b))
- **ui:** Add shape before and above to the smartart design ribbon ([6a1c8d8](https://github.com/ChristopherVR/ooxml/commit/6a1c8d88414c4d2673ea289da043032558c10db3))
- **ui:** Draw the pptx inspector Recent Colors on the shared colour grid ([#174](https://github.com/ChristopherVR/ooxml/issues/174)) ([8f99d4a](https://github.com/ChristopherVR/ooxml/commit/8f99d4a3b1bf0750b51279b374992ffe338fb33a))

### Bug Fixes

- **ui:** Keep the smartart picker css on design tokens ([a58dddd](https://github.com/ChristopherVR/ooxml/commit/a58dddd33cfb6a81ebc0100796d972a88e8bf756))
- **ui:** Make the chart Format pane host its own landmark ([9b247d8](https://github.com/ChristopherVR/ooxml/commit/9b247d8ee4886eef31141eacc7328eb726460285))
- **ui:** Close the smartart text pane when a new document opens ([5e7f7f4](https://github.com/ChristopherVR/ooxml/commit/5e7f7f420c101f078f6669829f21105b047dbc4a))
- **ui:** Use tokens for the chart data sheet lengths ([ba916fe](https://github.com/ChristopherVR/ooxml/commit/ba916fe276f76bc5bc6152e51fbd0b079dc377a0))
- **ui:** Keep an open inline draft outstanding on a clean editor ([032ca5e](https://github.com/ChristopherVR/ooxml/commit/032ca5e79f35715b644f5815cd901851ce338e63))
- **xlsx:** Never rewrite a chart part the model cannot carry ([ac136f7](https://github.com/ChristopherVR/ooxml/commit/ac136f7319080e129106b452504ca915310367f3))
- **ui:** Keep the smartart text pane attribute-free on construction ([ed54acf](https://github.com/ChristopherVR/ooxml/commit/ed54acfe2b3d7d6ddbebb909c0b7d31ad56aa60c))

### Other

- Shared chart data sheet (wave6-5) ([b546a73](https://github.com/ChristopherVR/ooxml/commit/b546a73c0eff334308473e8d970e72cd674534e0))
- Pptx headless controllers (wave6-2) ([41dc33b](https://github.com/ChristopherVR/ooxml/commit/41dc33be23af816e33e08983f29e08621d5ae32f))
- Shared binding kit (wave6-1) ([98ab396](https://github.com/ChristopherVR/ooxml/commit/98ab396a11b31675c0266acd5242060412642bd3))
- Shared smartart picker and insert dialogs (wave6-6) ([60c4372](https://github.com/ChristopherVR/ooxml/commit/60c437219dc3e495238bb0760e17a8036e511f41))
- Shared chart format pane (wave6-7) ([0324c80](https://github.com/ChristopherVR/ooxml/commit/0324c80633332e602ce813bc64b0e231ab6b64af))
- Pptx autosave, recovery and collaboration controllers (wave6-10) ([e48da7a](https://github.com/ChristopherVR/ooxml/commit/e48da7a6ffb025682d27314d537868355512916f))
- Pptx inspector field descriptors (wave6-12) ([a360ffc](https://github.com/ChristopherVR/ooxml/commit/a360ffcbec5303ebe7d427c5e442f99d82e72d06))
- Word chart editing (wave6-11) ([45ecd4b](https://github.com/ChristopherVR/ooxml/commit/45ecd4b144f4195cfa4cbe85763b87fbca162470))
- Shared chart design galleries and Visio chart editing (wave6-14) ([692e476](https://github.com/ChristopherVR/ooxml/commit/692e4763f28083d3d280b78a2e1a73e13f77499b))
- Bring wave6-integration into wave6-13 ([0b881ed](https://github.com/ChristopherVR/ooxml/commit/0b881ed1a85fe81295e0e68f7f92bd137e65f91b))
- Word SmartArt editing (wave6-13) ([751ba15](https://github.com/ChristopherVR/ooxml/commit/751ba157ca578e8ff6b57371a243180101ed562e))
- Autosave uncommitted inline text (wave6-10b) ([d75cc4d](https://github.com/ChristopherVR/ooxml/commit/d75cc4dc43d86717653481c6237679117ad586a6))
- Word chart Format pane, chart resizing and shared pane translations (wave6-17) ([d6ac348](https://github.com/ChristopherVR/ooxml/commit/d6ac3489fd3e8ed959f4978b4de8fd4674ee71b3))
- Shared pptx canvas gestures, group selection and show steps (wave6-16) ([2f0df81](https://github.com/ChristopherVR/ooxml/commit/2f0df81355f1c3e4db3e12a8d39489b5d4c23825))
- Excel SmartArt editing on the shared diagram core (wave6-20) ([c5fdb99](https://github.com/ChristopherVR/ooxml/commit/c5fdb9919cfce94ae9daac4d1079ca235c0c5183))
- Excel chart editing over ChartSpace (wave6-18) ([ce75f7f](https://github.com/ChristopherVR/ooxml/commit/ce75f7faba40314ebc8c6de2a43c757328aa4c40))
- Pptx SmartArt text pane on the shared element (wave6-19) ([e025597](https://github.com/ChristopherVR/ooxml/commit/e025597647c9b19da2c8a308e0cc44734c569c4d))
- Bring origin/main into wave 6 ([2fedfaa](https://github.com/ChristopherVR/ooxml/commit/2fedfaae708c279044fdf86ea192315e366f80da))
- Ooxml-ui and shared element docs (docs6-1) ([c1635a1](https://github.com/ChristopherVR/ooxml/commit/c1635a146f796af9f810eebc2befb81546e40ea9))

### Refactor

- **teams:** Move bindTeams into ooxml-ui/teams on the binding kit ([fd417a5](https://github.com/ChristopherVR/ooxml/commit/fd417a515f76b580af69acc5b1e319d15d41fee5))
- **diagram:** Move built-in smartart definitions to diagram/builtin ([d673145](https://github.com/ChristopherVR/ooxml/commit/d6731456c840ef85032e490f60c3492b36cd7445))
- **ui:** Ship the chart Format pane's own translations ([d6c3d65](https://github.com/ChristopherVR/ooxml/commit/d6c3d6539cf8f28ba5032959a7e2bbd0076f15ae))
- **ui:** Run every pptx canvas gesture on the shared controller ([f10083a](https://github.com/ChristopherVR/ooxml/commit/f10083abf1c3dfc34dd7d2b0e0107ad8dadd0343))
- **ui:** Decide pptx slide show steps once for every binding ([582e31f](https://github.com/ChristopherVR/ooxml/commit/582e31ff532e343f589e3345360783e275704172))
- **diagram:** Share the smartart ui strings with every product ([b96c393](https://github.com/ChristopherVR/ooxml/commit/b96c393e820e88317bda0dea1ab25eb9e20b8b26))
- **ui:** Share the smartart text pane wiring and design list ([5a051b5](https://github.com/ChristopherVR/ooxml/commit/5a051b50dc9983f8979d3bdf96224254fd901fa0))

### Documentation

- **ui:** Document the ooxml-ui/bindings kit and its provenance ([7f53c90](https://github.com/ChristopherVR/ooxml/commit/7f53c90123674e26962d5a0f6e94718c4f1314e1))
- **pptx:** Record the autosave, recovery and collaboration controllers ([6bbbef7](https://github.com/ChristopherVR/ooxml/commit/6bbbef778175cc320c152f4587014dc435d6d8b6))
- **ui:** Document the binding kit, chart and SmartArt elements ([a3dd7b8](https://github.com/ChristopherVR/ooxml/commit/a3dd7b81d6ad1fe639e8f8c929556ea4c1205289))

### Chores

- **ui:** Regenerate the custom elements manifest after the merges ([ebb0650](https://github.com/ChristopherVR/ooxml/commit/ebb06500d5fe9d43bfee8a9773bae6a01307bd4c))

## [1.25.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.25.0) - 2026-10-23

### Features

- **ui:** Add a shared progress dialog for the pptx export modal ([#175](https://github.com/ChristopherVR/ooxml/issues/175)) ([05ca9c0](https://github.com/ChristopherVR/ooxml/commit/05ca9c0a9c3fd4726fed6ae9cacd9736512d30a3))
- **ui:** Share the pptx read-only banner session ([#176](https://github.com/ChristopherVR/ooxml/issues/176)) ([43effb0](https://github.com/ChristopherVR/ooxml/commit/43effb07fa8a71977557b345da1913de3646a59a))

### Bug Fixes

- **ui:** Keep a selected float's handles through a print relayout ([#177](https://github.com/ChristopherVR/ooxml/issues/177)) ([eeda2bf](https://github.com/ChristopherVR/ooxml/commit/eeda2bfe52a643ffa9c878bbad15502e7b14e059))

### Performance

- **ui:** Let html2canvas clone only the captured element's branch ([#171](https://github.com/ChristopherVR/ooxml/issues/171)) ([ee0cd6e](https://github.com/ChristopherVR/ooxml/commit/ee0cd6e8045c2f0271c511909981dbe7d10677be))

## [1.24.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.24.0) - 2026-10-22

### Features

- **ui:** Move the pptx inspector Quick Styles onto the shared gallery ([#168](https://github.com/ChristopherVR/ooxml/issues/168)) ([978fdbd](https://github.com/ChristopherVR/ooxml/commit/978fdbdb82335f24a0496ba1bf1152a7018cee63))
- **ui:** Build the pptx status bar state in one place ([#169](https://github.com/ChristopherVR/ooxml/issues/169)) ([0af0608](https://github.com/ChristopherVR/ooxml/commit/0af06085a54134ef3679d66f3319c50d8527a960))

### Bug Fixes

- **docx:** Follow-up fixes for content controls in table cells ([#166](https://github.com/ChristopherVR/ooxml/issues/166)) ([47b0e0f](https://github.com/ChristopherVR/ooxml/commit/47b0e0ffde6a022b40969936acb9c734de4cb8cc))
- **docx:** Keep a protected form's text field values unformatted ([#167](https://github.com/ChristopherVR/ooxml/issues/167)) ([cb21dff](https://github.com/ChristopherVR/ooxml/commit/cb21dff2988184e192b30192b807ff037a1e894e))
- **ui:** Keep 3d smartart fill swatches while crossing a node label ([1099185](https://github.com/ChristopherVR/ooxml/commit/1099185aa0c1b7f1a0b4600ec0863ba879e2be40))
- **pptx:** Keep the outer half of centred outlines on clipped shapes ([df3ca02](https://github.com/ChristopherVR/ooxml/commit/df3ca028919989f55a8a5fdc3c3cb8996c09987e))
- **ui:** Paint the morph overlay in one stacking order ([9f5a11f](https://github.com/ChristopherVR/ooxml/commit/9f5a11fa15c3c31eb06551decda93b96b7841b94))

### Testing

- **pptx:** Cover the stroked clip widening in every binding ([0c29435](https://github.com/ChristopherVR/ooxml/commit/0c2943500ac3026066aa699d26ed758bca2891bd))

## [1.23.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.23.1) - 2026-10-22

### Bug Fixes

- **ui:** Fit the pptx slide to sub-pixel viewport sizes ([#165](https://github.com/ChristopherVR/ooxml/issues/165)) ([d09a71d](https://github.com/ChristopherVR/ooxml/commit/d09a71d1e478eebc28edec2af309e7f4b0a69dbb))

### Testing

- **ci:** Check packed browser entries for node-only modules ([0420bef](https://github.com/ChristopherVR/ooxml/commit/0420bef6f98e8718a9051bc4a945980a57edf435))

## [1.23.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.23.0) - 2026-10-22

### Features

- **visio:** Add file-command and host-owned storage to the viewer ([0c8e284](https://github.com/ChristopherVR/ooxml/commit/0c8e284015fe1cc1b895c840900482ba12f8cda4))
- **docx:** Route save and open through host-owned storage ([ec27cd2](https://github.com/ChristopherVR/ooxml/commit/ec27cd28c4f594446e08b60ab05db2b64b72c683))
- **xlsx:** Route save and open through host-owned storage ([ef768a6](https://github.com/ChristopherVR/ooxml/commit/ef768a684f558275071be347d68406503aef8c23))
- **pptx:** Route saves and recovery through host-owned storage ([4ad5655](https://github.com/ChristopherVR/ooxml/commit/4ad565525269ef0284114efad6d5e4a7bed756e4))
- **ui:** Host regions, file tab pages and menu commands for every editor ([f2b24f1](https://github.com/ChristopherVR/ooxml/commit/f2b24f1ddb929b299a1a8b5d6fa887ca45921941))
- **docx:** Take the shared customization contract in <docx-editor> ([65f05d3](https://github.com/ChristopherVR/ooxml/commit/65f05d3d70cc28e6633f300fb4758aca7ba34184))
- **visio:** Take the shared customization contract in <visio-viewer> ([3a6bb30](https://github.com/ChristopherVR/ooxml/commit/3a6bb305b8ac04f0942b40e8cdfbd887093c6112))
- **xlsx:** Take the shared customization contract in <xlsx-editor> ([f96a544](https://github.com/ChristopherVR/ooxml/commit/f96a5449a6a36fba59997197b484ddefb4f2d8e8))
- **embedding:** Tidy menu separators around hidden entries ([c4e6101](https://github.com/ChristopherVR/ooxml/commit/c4e6101b620e8ef9bc1c71387203232833015cf0))
- **xlsx:** Offer host menu commands on header and sheet-tab menus ([ebef1b8](https://github.com/ChristopherVR/ooxml/commit/ebef1b8a1102c568b1a7a89ab5c3390f7887aa82))
- **visio:** Accept readOnly as the inverse of canEdit ([fbc325b](https://github.com/ChristopherVR/ooxml/commit/fbc325be8c9c12a7c2e4a3affd7af2428ba4ed49))
- **pptx:** Add readOnly to the five viewer bindings ([4aadd67](https://github.com/ChristopherVR/ooxml/commit/4aadd678969d4b2d4811d86880b91c79ba7ca3b6))
- **pptx:** Add a shared autosave status kind for host events ([4b1f7fb](https://github.com/ChristopherVR/ooxml/commit/4b1f7fb0ed84b5ab309a155039a1f0a23f197bb2))
- **pptx:** Report the missing host events from the react viewer ([2ba8c58](https://github.com/ChristopherVR/ooxml/commit/2ba8c58d45446cf912eab5d3c4c026a55fd50a3e))
- **pptx:** Report the missing host events from the vue viewer ([37167d2](https://github.com/ChristopherVR/ooxml/commit/37167d234b435780fcfe63bd4733a413ff84f11a))
- **pptx:** Report the missing host events from the svelte viewer ([08bdc7d](https://github.com/ChristopherVR/ooxml/commit/08bdc7dc04ef235c86670df8747022f3718f38cb))
- **pptx:** Report the missing host events from the angular viewer ([94b9de4](https://github.com/ChristopherVR/ooxml/commit/94b9de473167c68e3b678636f6453af237d7029c))
- **pptx:** Report the missing host events from the vanilla viewer ([d6590fd](https://github.com/ChristopherVR/ooxml/commit/d6590fd6f61ca77f92a6b49001445eb434c548b0))
- **embedding:** Land the host customization, read-only and storage contracts ([822a6a0](https://github.com/ChristopherVR/ooxml/commit/822a6a073840b9e9d1671476542322b28332dc42))

### Bug Fixes

- **pptx:** Scope the viewer stylesheet reset to the viewer roots ([c390b2b](https://github.com/ChristopherVR/ooxml/commit/c390b2ba2f0ec7811c3554b9989346c6e8cd927d))
- **visio:** Keep autorecover until a host save succeeds ([02dab92](https://github.com/ChristopherVR/ooxml/commit/02dab92d60fed753538b1363baa5ece11488577f))
- **docx:** Keep edits made during a host save unsaved ([019bc7b](https://github.com/ChristopherVR/ooxml/commit/019bc7b33bade1dd16565507866d309be2479684))
- **xlsx:** Keep edits made during a host save unsaved ([03f2a86](https://github.com/ChristopherVR/ooxml/commit/03f2a863bc262fad1fab8a3fc5713702f769bf95))
- **pptx:** Report host save failures and use host recovery everywhere ([8e982c8](https://github.com/ChristopherVR/ooxml/commit/8e982c8576f656d10200a45cc1708a5ac8e14ed6))
- **xlsx:** Hide context-menu entries whose action is hidden ([f28dbf8](https://github.com/ChristopherVR/ooxml/commit/f28dbf85271455c1151587d475794b4cf167c2e6))
- **visio:** Hide Quick Access Save and tidy menus under capabilities ([f33e6b9](https://github.com/ChristopherVR/ooxml/commit/f33e6b9d766de0ae995d651714b1fb5fe2652059))
- **docx:** Keep capability-hidden commands out of Customize Ribbon ([845285f](https://github.com/ChristopherVR/ooxml/commit/845285f35873cb6f72ddcd662227f0644b877c27))
- **xlsx:** Keep a viewer role read-only when the host clears readOnly ([fe3a56b](https://github.com/ChristopherVR/ooxml/commit/fe3a56be1d0100543bb170627b99a966d4912b52))
- **docx:** Make a viewer collaboration role go through readOnly ([d2fd1a8](https://github.com/ChristopherVR/ooxml/commit/d2fd1a8dd63fc5a760ebf45b5203d569287e0d27))
- **docx:** Report read-only with the lock and host switch ([735fb0d](https://github.com/ChristopherVR/ooxml/commit/735fb0d78ff18dc71eeeb83db2a76f26e423ba30))
- **xlsx:** Report read-only with the lock and host switch ([782adb9](https://github.com/ChristopherVR/ooxml/commit/782adb95a4c8ad4dded13d73e8a5fa5aee2c8666))
- **xlsx:** Keep context menu groups apart when an entry is hidden ([8364768](https://github.com/ChristopherVR/ooxml/commit/8364768bb879abda5cb7b14462ab956012df6fa4))
- **docx:** Honour find: false in Ctrl+F and the shortcut help ([f38d2fa](https://github.com/ChristopherVR/ooxml/commit/f38d2fae33cad0444e201ab99635d56a985c9b26))
- **xlsx:** Use the shared menu separator rule and test the locks ([9f07a35](https://github.com/ChristopherVR/ooxml/commit/9f07a35cd83bd6ae64bc9300f9c7220879b29a91))
- **visio:** Keep capability-hidden commands out of Tell me ([c5d6bb9](https://github.com/ChristopherVR/ooxml/commit/c5d6bb99ca9d21adba12f30e5546bccd9cf10fff))

### Other

- Integrate the customization contract into host storage ([629554b](https://github.com/ChristopherVR/ooxml/commit/629554b3030728bfe16e11ac8ae5b2530bb28a17))
- Integrate the pptx binding events into host storage ([08272a2](https://github.com/ChristopherVR/ooxml/commit/08272a298c8b249aa0bf143b689ff01f66663309))
- Bring origin/main into the embedding work ([a3711a1](https://github.com/ChristopherVR/ooxml/commit/a3711a14049a2cd11b994e76eafec039db2dc2de))

### Performance

- **visio:** Keep the parse worker alive between page reads ([50638ff](https://github.com/ChristopherVR/ooxml/commit/50638ffcdc4789c390147d6d32b7365345e47964))
- **ui:** Re-export pptx text helpers from core by name ([b120642](https://github.com/ChristopherVR/ooxml/commit/b12064294a367faf44da377c55d1255b2fa75729))

### Refactor

- **pptx:** Base the customization types on the shared contract ([60b71d3](https://github.com/ChristopherVR/ooxml/commit/60b71d3727de83a3c25c6bb7e5badba70d1037a6))

## [Unreleased]

### Documentation

- Fix stale paths, counts and provenance in area docs ([95ad5db](https://github.com/ChristopherVR/ooxml/commit/95ad5db34b977df09e9a563b6ac72305cddd8ae7))
- Point script, e2e and plan references at real paths ([eec05e2](https://github.com/ChristopherVR/ooxml/commit/eec05e293e6149c0ecf2dd3c863694721949294a))
- **ui:** Describe the ui decisions page as it is now ([c37c73a](https://github.com/ChristopherVR/ooxml/commit/c37c73afb4c4bf6bce8b637c524d76184b44689c))

## [1.22.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.22.0) - 2026-10-22

### Features

- **xlsx:** Let hosts own the data-validation alert in building blocks ([fcbe367](https://github.com/ChristopherVR/ooxml/commit/fcbe367f5cfe366cc425796e3fdff9c31aa99e25))
- **visio:** Expose the text and connector tools on the standalone canvas ([8b5b094](https://github.com/ChristopherVR/ooxml/commit/8b5b09450f875c000415cee721fe1a6c74bd8ccf))
- **visio:** Confirm owner write-back and report its status ([ef58158](https://github.com/ChristopherVR/ooxml/commit/ef5815875434f3ce62ef0f743a16c568e8a25e45))
- **pptx:** Confirm owner write-back and report its status ([2cb779f](https://github.com/ChristopherVR/ooxml/commit/2cb779f606c7d8d0778c11be830433fc93f728c3))

## [1.21.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.21.0) - 2026-10-22

### Features

- **pptx:** Report the shared collaboration state from every binding ([62752ef](https://github.com/ChristopherVR/ooxml/commit/62752efd7b2f9df8372db485cd23c2a6ed5f15ee))
- **ui:** Complete the docx surface building blocks ([e3b34f9](https://github.com/ChristopherVR/ooxml/commit/e3b34f96dcaacd740ab7f7272b5567a6e287f392))
- **xlsx:** Report validation, host dialogs and state in surface props ([11ce627](https://github.com/ChristopherVR/ooxml/commit/11ce6271694e47c6fccd3d40040a44d1ae8ca4c9))
- **ui:** Give the standalone visio canvas the full viewer's editing ([672522f](https://github.com/ChristopherVR/ooxml/commit/672522ffd012adf4bf6526aadc5c3bfdfbcca95e))
- **pptx:** Connect through a provider, webrtc or same-browser room ([4ae5288](https://github.com/ChristopherVR/ooxml/commit/4ae528882a33ec93730f30bf642589a00b6edf06))
- **visio:** Merge collaboration per shape, with cursors and write-back ([3d1564c](https://github.com/ChristopherVR/ooxml/commit/3d1564caa98d86b97bd7a384bd9d11fe533435f7))

### Bug Fixes

- **pptx:** Cover transition direction names the travel, not the edge ([e9a53d3](https://github.com/ChristopherVR/ooxml/commit/e9a53d3ae5fe409b035b4c37929605eccad2e373))
- **pptx:** Do not morph-pair pictures that paint different images ([87f9a03](https://github.com/ChristopherVR/ooxml/commit/87f9a03d162803de7189e812a0455e5ac3fb7398))
- **pptx:** Morph a picture's transparency change instead of popping it ([16485be](https://github.com/ChristopherVR/ooxml/commit/16485be1649e09a4c5d81f12fddc401805dd6389))
- **pptx:** Do not morph-pair pictures that paint different images ([a60887d](https://github.com/ChristopherVR/ooxml/commit/a60887d1bda1af1d067a0adfa2b9673a6eae62d3))
- **xlsx:** Name the share opener like the other building blocks ([1346849](https://github.com/ChristopherVR/ooxml/commit/1346849e085724ef8a4810cf540f8d802fd47cee))
- **docx:** Name the toolbar openers apart from the host options ([d5bc691](https://github.com/ChristopherVR/ooxml/commit/d5bc691e2aaa946147e55edf590a61f64c7a671a))

## [1.20.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.20.0) - 2026-10-21

### Features

- **ui:** Draw and operate content controls around table cells ([70dcd1e](https://github.com/ChristopherVR/ooxml/commit/70dcd1ec8550b8e469ea8f9c94c6104241e7c90f))
- **docx:** Fill legacy form fields and honour forms protection ([8ab5a99](https://github.com/ChristopherVR/ooxml/commit/8ab5a99954432d51ddf8df92c4d6a7dba619de8e))
- **docx:** Show the STYLEREF text of each page in Print Layout headers ([b82021a](https://github.com/ChristopherVR/ooxml/commit/b82021a062724fcdf96a45e88423f21b9382f380))
- **docx:** Update body STYLEREF fields with Update Fields ([985b721](https://github.com/ChristopherVR/ooxml/commit/985b7216deea2cfc274a9294d578c696d39733ee))
- **ui:** Add shared Help and Record ribbon models for pptx ([415cb6a](https://github.com/ChristopherVR/ooxml/commit/415cb6a2acbad4655daf910e3a78284215f91039))
- **ui:** Let the colour grid take a product's palette and selection ([81928c1](https://github.com/ChristopherVR/ooxml/commit/81928c17af5f4a6c00d1f2aac8da8514e051ae9f))
- **ui:** Let the colour grid take a product's palette and selection ([9993199](https://github.com/ChristopherVR/ooxml/commit/99931990b8db4fe7c495d9d7f771e7087d23968f))
- **ui:** Add a pptx colour grid alias and a deck palette adapter ([a98cb8b](https://github.com/ChristopherVR/ooxml/commit/a98cb8b8a1ab2a4c6dc78b5c7f7d25f519bc6b9a))
- **ui:** Let the colour grid fit a narrow pane ([8313b65](https://github.com/ChristopherVR/ooxml/commit/8313b65e5c53caab9adaeefa4a39dad1c77930e0))
- **ui:** Add a compact gallery panel for panes that apply at once ([20a95ad](https://github.com/ChristopherVR/ooxml/commit/20a95ad80844efe617d2e6cdbeffc0d2ba615b2d))
- **ui:** Add the pptx Text Warp gallery ([3dfd6da](https://github.com/ChristopherVR/ooxml/commit/3dfd6da2c813a87ee984aaef92ccdeba36f184d5))

### Bug Fixes

- **ui:** Refuse an incompatible pptx control before writing the theme ([da3b217](https://github.com/ChristopherVR/ooxml/commit/da3b217b59082268bd58dcd964af88b5e1854222))
- **ui:** Hide the xlsx ribbon overflow button once its group unfolds ([c6240f0](https://github.com/ChristopherVR/ooxml/commit/c6240f051000c6ea2f6f36f2d1de7560887c333c))
- **ui:** Keep pptx status bar touch targets at 44px ([31b63f9](https://github.com/ChristopherVR/ooxml/commit/31b63f9f8bba36b9c0721c70506789dd132fcdcb))
- **ui:** Keep a table cell's content control when the cell is copied ([0bfa4ae](https://github.com/ChristopherVR/ooxml/commit/0bfa4ae5d7a76b8f86654f6de237e96895f1244e))
- **ui:** Operate the content control that was clicked ([7350c8e](https://github.com/ChristopherVR/ooxml/commit/7350c8efbd22a6cd77e7b25330fad1e75f497c75))
- **ui:** Save the row controls of a merged table as the editor has them ([bf09c28](https://github.com/ChristopherVR/ooxml/commit/bf09c28e152ac9d52f551ada674a9ceaafec2ada))
- **docx:** Write a new control's verbatim properties only as properties ([a5db4d4](https://github.com/ChristopherVR/ooxml/commit/a5db4d452204fe08f993e69e4fb4104bdd4aeea6))
- **docx:** Remove a temporary block control that holds a table ([5270cfa](https://github.com/ChristopherVR/ooxml/commit/5270cfa67fb8b0935588e92e22ba8b298c7549c3))
- **docx:** Take a content control from pasted HTML only when it is one ([72e8a53](https://github.com/ChristopherVR/ooxml/commit/72e8a5310895e2ea5022921ec768b7c718adc6fa))
- **docx:** Check pasted cell, row and block controls like inline ones ([5556931](https://github.com/ChristopherVR/ooxml/commit/5556931fcfc309ab3811e21e23468fa1b01d823d))
- **docx:** Keep a cell control the editor holds none for ([4c5d208](https://github.com/ChristopherVR/ooxml/commit/4c5d2085f0429ee3158e57cdc09aeb6b682ba2da))
- **docx:** Apply a cell control's rules to a paste ([4a59e85](https://github.com/ChristopherVR/ooxml/commit/4a59e85b592c21601e57b9ee28e537fd1b108245))
- **docx:** Take and write only values of a control's own kinds ([cd0d434](https://github.com/ChristopherVR/ooxml/commit/cd0d434b0c03f4b691dd412d2ac9fdaf6faddbe1))
- **docx:** Take no pasted control nested deeper than a control is ([0578920](https://github.com/ChristopherVR/ooxml/commit/057892030a4a39478d50cba97fa1f528bb5857d9))
- **docx:** Edit paragraphs that hold proofing marks, symbols and smart tags ([8d2b489](https://github.com/ChristopherVR/ooxml/commit/8d2b48976c96322b0be46a5ee1a716d8f500fcb3))
- **docx:** Honour content control locks around legacy form fields ([1a7e72f](https://github.com/ChristopherVR/ooxml/commit/1a7e72fd20b89022fc197ecce7cd4eab07c99ba2))
- **docx:** Keep headers, footers and notes read-only under forms protection ([4be8e69](https://github.com/ChristopherVR/ooxml/commit/4be8e69364180135598db377a0e781fe7182909c))
- **docx:** Place unprotected sections of a protected form as layout does ([23e746c](https://github.com/ChristopherVR/ooxml/commit/23e746c857a46baf3ac2a11f9a610900c2a9212a))
- **docx:** Let the editor renumber split paragraphs in a protected form ([3e338e5](https://github.com/ChristopherVR/ooxml/commit/3e338e5017a620acad9b0b011e09c5ec91f5dcd3))
- **docx:** Operate form check boxes and drop-downs from the keyboard ([b0eb45d](https://github.com/ChristopherVR/ooxml/commit/b0eb45dd8f780b0dd82b3d11fc2e5a309c7d6ff9))
- **docx:** Operate form fields only at the caret the browser shows ([e20eb78](https://github.com/ChristopherVR/ooxml/commit/e20eb78776152161855c90746760720e5315de5b))
- **docx:** Keep markers at their characters in merged tracked runs ([ddab61b](https://github.com/ChristopherVR/ooxml/commit/ddab61b8e7da6bddb6e5048fd4fccdbe0a986dfd))
- **docx:** Keep a hyperlink's markup when its whole label is replaced ([57e059d](https://github.com/ChristopherVR/ooxml/commit/57e059d7b3fb4b3515277c81c0a83b4388dc4bc8))
- **docx:** Find words that hold soft hyphens ([7dc06aa](https://github.com/ChristopherVR/ooxml/commit/7dc06aa7e6771e95779a9752e63720f1b0144fd0))
- **docx:** Change run boundaries over identical unmodeled properties ([38c2ad8](https://github.com/ChristopherVR/ooxml/commit/38c2ad8e45f833c800f430c9b6ac5e58cd25ab1a))
- **docx:** Pick the drop-down entry chosen when names repeat ([02389cc](https://github.com/ChristopherVR/ooxml/commit/02389cc4c61e77a918426f84b51748359f5f495b))
- **docx:** Pick in the drop-down field the list was opened for ([b1625b6](https://github.com/ChristopherVR/ooxml/commit/b1625b6909f3d9945ed4efef35d656f7d2d87281))
- **docx:** Keep a form field's bookmark around it when the field moves ([42dcb86](https://github.com/ChristopherVR/ooxml/commit/42dcb86ba0f9a2668c22f8463cc02ab4272df847))
- **docx:** Keep a pasted tab ordinary beside a positional tab ([e31ea3a](https://github.com/ChristopherVR/ooxml/commit/e31ea3a1f8fef35058c6dd239bac8a88f0555cb7))
- **docx:** Keep a protected form's fields from taking formatting ([e137fb6](https://github.com/ChristopherVR/ooxml/commit/e137fb69fbfee30f6e7661d34208deeb85078cfb))
- **docx:** Format a CHARFORMAT STYLEREF result like its field name ([8030a2f](https://github.com/ChristopherVR/ooxml/commit/8030a2f04c5e10aa1c9d37ffae987d1796d676fb))
- **docx:** Count a paragraph box without lines as shown on its page ([3b91863](https://github.com/ChristopherVR/ooxml/commit/3b918630519025cbdf75a136fb672e94eb1bdfc2))
- **docx:** Clear a body STYLEREF result in Update Fields ([b173820](https://github.com/ChristopherVR/ooxml/commit/b1738206c0606a95963611fad547d8eb466560c8))
- **docx:** Reformat a CHARFORMAT STYLEREF result whose text is current ([c5687d5](https://github.com/ChristopherVR/ooxml/commit/c5687d5bcc7afdae91d3f1f721e2b22cfa08ef98))
- **docx:** Keep line breaks in a field result when updating fields ([b6de6e4](https://github.com/ChristopherVR/ooxml/commit/b6de6e45548af97772a4cff70b49f99765794322))
- **docx:** Keep field results out of text a revision deletes ([c6b59e4](https://github.com/ChristopherVR/ooxml/commit/c6b59e4d16aa87f65e1ea7b5716d162e01e5143d))
- **docx:** Update fields that read other fields in one Update Fields ([4700386](https://github.com/ChristopherVR/ooxml/commit/47003860f98f36abfdd2d019618d8c06c98e2a4c))
- **pptx:** Render weight-named font families at their weight ([7188288](https://github.com/ChristopherVR/ooxml/commit/718828829585145b461742c04e030fe3fbbd2d52))
- **pptx:** Render style-named font families in their style ([5413be6](https://github.com/ChristopherVR/ooxml/commit/5413be6b74a6409c8a2f1454e1a1cf4c4f1b8ba8))
- **pptx:** Apply named weights and styles to Vue WordArt and bullet fonts ([fe6e687](https://github.com/ChristopherVR/ooxml/commit/fe6e687b27c70831b42b4e5d152cbfe5292774c1))
- **ui:** Stretch the ribbon section to fill the ribbon row ([09a3996](https://github.com/ChristopherVR/ooxml/commit/09a399638121bdf93f821ef6ac71e31b46e5c0dc))
- **ui:** Size the colour grid's theme rows to its palette ([cf54101](https://github.com/ChristopherVR/ooxml/commit/cf541015d1015edae897d37298c7c5f10c89cdff))
- **color:** Require each palette variant to name its step ([70d7d9a](https://github.com/ChristopherVR/ooxml/commit/70d7d9a949e9dc5289bacf33bf63bd9af4c9f258))
- **ui:** Keep a short palette column in place in the colour grid ([f7b8724](https://github.com/ChristopherVR/ooxml/commit/f7b872425606ba592699a796dc87123d8c8efa38))
- **ui:** Size the colour grid's theme rows to its palette ([b9b56b5](https://github.com/ChristopherVR/ooxml/commit/b9b56b506d9948d3718d51a65fff874cebfd05b4))
- **color:** Require each palette variant to name its step ([3135862](https://github.com/ChristopherVR/ooxml/commit/3135862978fd352498d977335777555ba519428a))
- **ui:** Keep a short palette column in place in the colour grid ([8297a4b](https://github.com/ChristopherVR/ooxml/commit/8297a4b1e694670c9f98b4f74d544e89800b4185))
- **ui:** Let the pptx ribbon gallery draw as a panel ([b016984](https://github.com/ChristopherVR/ooxml/commit/b0169849e9f1496c660d34d919b8705b98c81686))
- **docx:** Write a new content control's properties only when valid ([3a8e23a](https://github.com/ChristopherVR/ooxml/commit/3a8e23ac2df41db82357568749240592eab361a5))
- **docx:** Keep foreign verbatim properties out of pasted controls ([9ee6664](https://github.com/ChristopherVR/ooxml/commit/9ee666419ca8fdcf4bea3a3f58753011057a798f))
- **docx:** Keep a copied control's binding and check extension types ([19e6e78](https://github.com/ChristopherVR/ooxml/commit/19e6e785a34c94e0e8bf86e92dc4def22e0972fc))
- **docx:** Take and write only values of a control's own kinds ([cb4b8e1](https://github.com/ChristopherVR/ooxml/commit/cb4b8e148a3666da6abf9175cc3760699a38a4a0))
- **pptx:** Cover transition direction names the travel, not the edge ([1b8e853](https://github.com/ChristopherVR/ooxml/commit/1b8e853abd84290590fd8402252bd1b47791af62))
- **pptx:** Morph a picture's transparency change instead of popping it ([cf1defe](https://github.com/ChristopherVR/ooxml/commit/cf1defe0c0a6fe9f41e46496fd1801edf028484b))

### Testing

- **ui:** Keep row content controls when text is typed in their table ([714de26](https://github.com/ChristopherVR/ooxml/commit/714de26613dc4a37985e6fbe4aa23e2920f63e55))
- **ui:** Keep block controls around a table and in a cell on save ([0702ce5](https://github.com/ChristopherVR/ooxml/commit/0702ce5ed69845836fe57841fbbbd2774da5b810))
- **ui:** Drop dragged content controls through the editor's handler ([dfdf11c](https://github.com/ChristopherVR/ooxml/commit/dfdf11c5324c4a89bbe6cdb81b34572bdd1eb071))

## [1.19.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.19.0) - 2026-10-21

### Features

- **docx:** Expose composable editor building blocks ([79bf480](https://github.com/ChristopherVR/ooxml/commit/79bf4801d8efb256a3e3e6fa81cca2613e6fd0fd))
- **xlsx:** Expose composable spreadsheet building blocks ([9aef499](https://github.com/ChristopherVR/ooxml/commit/9aef499f76196be6dd008ae873ac8f0d4caeeb58))
- **visio:** Expose canvas building blocks and host permissions ([e464a1c](https://github.com/ChristopherVR/ooxml/commit/e464a1c0399434430925e0e59b430b5788f5d8d9))
- **ui:** Share scoped themes across native building blocks ([fdd349c](https://github.com/ChristopherVR/ooxml/commit/fdd349c470866b73c22722c9967052fd41e851c4))
- **visio:** Theme native building blocks with shared office tokens ([f86b882](https://github.com/ChristopherVR/ooxml/commit/f86b882e2081540997f14af754805c573b372dc9))
- **docx:** Inherit shared office themes across editor blocks ([3adb658](https://github.com/ChristopherVR/ooxml/commit/3adb658f212e93a49beec631a618c8802b0c183a))
- **xlsx:** Share office themes across editor building blocks ([a791ec2](https://github.com/ChristopherVR/ooxml/commit/a791ec2e68956921006c719397803e603286a8c0))

### Bug Fixes

- **pptx:** Avoid morphing unrelated picture artwork ([294db0b](https://github.com/ChristopherVR/ooxml/commit/294db0b90b1a667af15ab6b4beb30901461b5dd4))
- **ui:** Harden composition lifecycle and consumer checks ([6aa52be](https://github.com/ChristopherVR/ooxml/commit/6aa52be88175ca4f46f6f3b1c223ef06a8f1f915))
- **ui:** Preserve live formula drafts and runtime compatibility ([3a7d4f1](https://github.com/ChristopherVR/ooxml/commit/3a7d4f184658c4d69b04bbd36bab7afa3896dd9e))
- **ui:** Retain scoped fonts on standalone native fields ([8e1a824](https://github.com/ChristopherVR/ooxml/commit/8e1a82401db83b3d8e85749ba1cfe9a1a8b69ab1))
- **ui:** Install scoped themes in embedding shadow roots ([5c4c5d7](https://github.com/ChristopherVR/ooxml/commit/5c4c5d7409e1a68915e679981e4a4e1943ba2e4a))
- **visio:** Honor themes inside application shadow roots ([a6d7738](https://github.com/ChristopherVR/ooxml/commit/a6d7738d25f03dbbaacbb381fd789775d9cb5c0d))
- **docx:** Inherit themes inside embedding shadow roots ([874caef](https://github.com/ChristopherVR/ooxml/commit/874caef766ca224a90dd2188e7c5a3beb9b82eb9))
- **xlsx:** Install scoped themes only when connecting ([638dfd0](https://github.com/ChristopherVR/ooxml/commit/638dfd055896784dac6664e4dddb03edd735746d))
- **pptx:** Inherit shared office themes across native viewers ([8ae64f7](https://github.com/ChristopherVR/ooxml/commit/8ae64f7f72ea70c323fef9b6c712697c6c54aeb6))
- **pptx:** Preserve product roles in the office theme bridge ([98e749a](https://github.com/ChristopherVR/ooxml/commit/98e749a9db7942edab244ce85eff1c5b6a1b9f77))

### Refactor

- **ui:** Share legacy product theme compatibility aliases ([49a16c9](https://github.com/ChristopherVR/ooxml/commit/49a16c99e6e7d743fd891433d62bdeb3c346b91b))

### Documentation

- **ui:** Define the shared editor theme contract ([207c055](https://github.com/ChristopherVR/ooxml/commit/207c055d34abd0c17c72fc69ef26aab69cba7f02))

### Testing

- **ui:** Guard legacy theme scope compatibility ([627ff95](https://github.com/ChristopherVR/ooxml/commit/627ff9525568e642dbf1310d052d479771f92be9))
- **ui:** Preserve shared theme styles between worker tests ([2aa8974](https://github.com/ChristopherVR/ooxml/commit/2aa8974457360e1d8d59fa3a4bcc4af0051764f5))
- **pptx:** Assert scoped office theme bridge capture ([a66991f](https://github.com/ChristopherVR/ooxml/commit/a66991f26ab79782d6ffa3c48ae7f4057bda9126))
- **ui:** Rerun setup files in shared workers ([#114](https://github.com/ChristopherVR/ooxml/issues/114)) ([c681768](https://github.com/ChristopherVR/ooxml/commit/c681768ef0b7fe0550e606409a7d3dd626d91d02))

### Dependencies

- **deps:** Update dev tools and fix svelte type checks ([#107](https://github.com/ChristopherVR/ooxml/issues/107)) ([550eac2](https://github.com/ChristopherVR/ooxml/commit/550eac24d469d14245a0ac71789e01c8d5fb50f9))

### Chores

- Integrate latest main before full verification ([3bec814](https://github.com/ChristopherVR/ooxml/commit/3bec814857ae675f31eba14fcec59a3db4e1cb77))

## [1.18.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.18.3) - 2026-10-20

### Dependencies

- **deps:** Update emf-converter to 4.21.0 ([#106](https://github.com/ChristopherVR/ooxml/issues/106)) ([641ae31](https://github.com/ChristopherVR/ooxml/commit/641ae316b7de07ed6f3c5158e8b154c991e1b719))

## [1.18.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.18.2) - 2026-10-20

### Bug Fixes

- **ui:** Render freeform arrows with shared endpoint sizing ([dff5678](https://github.com/ChristopherVR/ooxml/commit/dff567825cde43c4fa46c0bb90afef8eb9e12782))
- **pptx:** Preserve metrics during staged text builds ([388c1b2](https://github.com/ChristopherVR/ooxml/commit/388c1b25b621e5409dd55a483922d8f7928f023e))

### Testing

- **ui:** Align marker assertions with powerpoint dimensions ([e5c2f76](https://github.com/ChristopherVR/ooxml/commit/e5c2f76e99e012c29412171c23dd7ade80640b5b))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([02d7713](https://github.com/ChristopherVR/ooxml/commit/02d7713ceb301921fd6c7706138d64f4c10a9d38))
- **deps:** Merge dependency update ([#94](https://github.com/ChristopherVR/ooxml/issues/94)) ([e381aba](https://github.com/ChristopherVR/ooxml/commit/e381abaa11794233cdea85a9dc6d098d4cb338c4))
- **deps:** Merge dependency update ([#95](https://github.com/ChristopherVR/ooxml/issues/95)) ([0926eac](https://github.com/ChristopherVR/ooxml/commit/0926eac231cb49749433fb7a9eac870cc7996e52))
- **deps:** Merge dependency update ([#96](https://github.com/ChristopherVR/ooxml/issues/96)) ([33b0ebb](https://github.com/ChristopherVR/ooxml/commit/33b0ebb6a16b4448d577c169c79187466d4148a3))
- **deps:** Merge dependency update ([#97](https://github.com/ChristopherVR/ooxml/issues/97)) ([8ef37ee](https://github.com/ChristopherVR/ooxml/commit/8ef37ee45829ad74631367cfd2d9c2c986536a60))

### Chores

- **deps-dev:** Bump tsup from 8.5.1 to 9.0.0 ([9835e80](https://github.com/ChristopherVR/ooxml/commit/9835e8038a9a271e37e286e524496513910553a6))
- **deps-dev:** Bump the development-minor-and-patch group with 14 updates ([1cdc60b](https://github.com/ChristopherVR/ooxml/commit/1cdc60b0f0a591304a2240ffcb550eccfd8d2487))
- **deps-dev:** Bump happy-dom from 20.14.6 to 21.0.3 ([b9bab0e](https://github.com/ChristopherVR/ooxml/commit/b9bab0e0ab3661d833feb74653788c81bde06c45))
- **pptx:** Integrate current main with dependency updates ([713239b](https://github.com/ChristopherVR/ooxml/commit/713239b3b9166d0010dcd058ea758c11ff2425c0))

## [1.18.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.18.1) - 2026-10-17

### Bug Fixes

- **pptx:** Bound image caches and dispose chart subscriptions ([0f2c004](https://github.com/ChristopherVR/ooxml/commit/0f2c0041b94c32293f8502bc299a4c18f586b3f3))

### Refactor

- **chart:** Share axis ranges and native gridline rendering ([8c26687](https://github.com/ChristopherVR/ooxml/commit/8c26687a7b3196955df602198528adc83fce259b))
- **chart:** Share pptx marker geometry with neutral rendering ([b246d63](https://github.com/ChristopherVR/ooxml/commit/b246d6315c32412298508d9b2a944b0c9bafc26b))

## [1.18.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.18.0) - 2026-10-17

### Features

- **ui:** Insert and edit charts as embedded objects in visio ([7fbea85](https://github.com/ChristopherVR/ooxml/commit/7fbea8563b1bfe5ca2b925c72fcdc5dbc0e23261))
- **ui:** Honour more visio options: language, spelling, tabs, toolbar ([95505e5](https://github.com/ChristopherVR/ooxml/commit/95505e5b7b9ab81529131a2f325b434332149d99))
- **ui:** Add the Mini Toolbar to visio ([d513a7e](https://github.com/ChristopherVR/ooxml/commit/d513a7e28329b41f2c9ba5daaec7638f78541100))
- **ui:** Add Live Preview to visio's style and theme galleries ([ddb7151](https://github.com/ChristopherVR/ooxml/commit/ddb7151622b8930111c030327e4767c2a10ddafe))
- **ui:** Add AutoRecover to visio's Save options ([b30dc43](https://github.com/ChristopherVR/ooxml/commit/b30dc43d8b181708640eb8c053755f539dd18242))
- **chart:** Draw data labels in the shared chart renderer ([32142ef](https://github.com/ChristopherVR/ooxml/commit/32142ef32c392548fdf5f79aa9d7f659356fac70))

### Bug Fixes

- **ui:** Keep gallery tiles intact when the visio language changes ([47455ef](https://github.com/ChristopherVR/ooxml/commit/47455ef95553dfa592c58ea65d24a0ff7aa756cd))
- **ui:** Stop galleries rebuilding their tiles and icons on every render ([35043f8](https://github.com/ChristopherVR/ooxml/commit/35043f833160d712d42b3b93f4dd6f8c4f8956e6))
- **ui:** Reject stale visio recovery offers ([5f4012c](https://github.com/ChristopherVR/ooxml/commit/5f4012c96e870b56444e41018c855a3200303651))

## [1.17.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.17.0) - 2026-10-17

### Features

- **ui:** Honour undo levels and ScreenTip style in visio options ([1ce62d3](https://github.com/ChristopherVR/ooxml/commit/1ce62d39fe7c7101f91ce93d4a34e612830946be))
- **ui:** Share the chart picker and add Insert > Chart to visio ([ab7f2ea](https://github.com/ChristopherVR/ooxml/commit/ab7f2ea0208f698b47def57f361b5a1f4eb457ba))

### Bug Fixes

- **ui:** Wire visio behaviour options and test them ([11bb768](https://github.com/ChristopherVR/ooxml/commit/11bb768187d87d55acff1f74f3809b48dba27924))
- **ui:** Keep the chart picker to declared design tokens ([406d92a](https://github.com/ChristopherVR/ooxml/commit/406d92a212de56fbd2751e80a81f5f4cb4ac1ae9))

### Testing

- **ui:** Drive the visio behaviour options through the dialog ([dc55882](https://github.com/ChristopherVR/ooxml/commit/dc55882dcf4dac95c42ef90abda4aa100bc49a1c))

## [1.16.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.16.0) - 2026-10-16

### Features

- **ui:** Choose a report filter with Values on rows ([b985bfb](https://github.com/ChristopherVR/ooxml/commit/b985bfb1b339fa254402b575d1b56fc3d9d94a13))
- **ui:** Caption a new PivotTable in the editor language ([7e7eb30](https://github.com/ChristopherVR/ooxml/commit/7e7eb30ece4ac17db7019089140a1decef3bce5b))
- **ui:** Translate the Teams elements in en, de, es, fr and zh-CN ([4bfb846](https://github.com/ChristopherVR/ooxml/commit/4bfb846c566bb24cd44fe789a64707df17adda51))
- **ui:** Add Effects and Background Styles galleries and hover preview ([fe19278](https://github.com/ChristopherVR/ooxml/commit/fe1927855182eae37051160f645ca6eff42c6b84))
- **ui:** Host the Design gallery preview and commit over deck state ([f3afeec](https://github.com/ChristopherVR/ooxml/commit/f3afeec39cbed7183e6b98606fcc6d6371dfc659))
- **ui:** Add Link and Date & Time to the phone Insert sheet ([f9962a5](https://github.com/ChristopherVR/ooxml/commit/f9962a5ddc0aebbaba8568f2203627c6989bc4c6))
- **ui:** Finish the chart Format pane's fills, 3-D and Text Options ([5bbd3db](https://github.com/ChristopherVR/ooxml/commit/5bbd3dbdab0c2177acfb3ba5afcbd682445359c4))
- **ui:** Draw chart picture, pattern, 3-D, text and line formats ([69b336b](https://github.com/ChristopherVR/ooxml/commit/69b336b7df631278a65ffb7ccefa67630430f847))

### Bug Fixes

- **ui:** Name the chart display units in words as office does ([206425d](https://github.com/ChristopherVR/ooxml/commit/206425d72c08a5ca01d8ef3986dc4aa6f2bdcf76))
- **ui:** Translate built-in SmartArt layout names in the Layouts gallery ([a48c035](https://github.com/ChristopherVR/ooxml/commit/a48c035a309cfadb46eb91e651839efaf559cf33))
- **ui:** Translate Compare change sentences and the waterfall legend ([f6f8e77](https://github.com/ChristopherVR/ooxml/commit/f6f8e77a0db1e2b418c5a326abae9b8a6a51124f))

### Testing

- **ui:** Refresh chart parity, manifest and locale checks after merge ([9bc34ea](https://github.com/ChristopherVR/ooxml/commit/9bc34eaafa0853af9e326c7ba5d0fea67aae80ef))
- **ui:** Keep the em-dash out of the teams locale test source ([bff7218](https://github.com/ChristopherVR/ooxml/commit/bff72183793478c22849c4201aa04770d8d028ba))

### Chores

- **ui:** Regenerate the element manifest for the gallery preview events ([916db87](https://github.com/ChristopherVR/ooxml/commit/916db8777efc2f2130a2c06d448b1d09022080f1))

## [1.15.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.15.0) - 2026-10-16

### Features

- **ui:** Add a sign-in screen to the teams app ([e6ccc71](https://github.com/ChristopherVR/ooxml/commit/e6ccc71008003355b99554441b1dc4a84d01e2fc))
- **ui:** Pick monthly and yearly repeats for a meeting ([bfc816a](https://github.com/ChristopherVR/ooxml/commit/bfc816a82c2c2670ae7f3dad7060bf37d86275b1))
- **ui:** Add the phone Insert sheet and a phone slide fit ([00d8320](https://github.com/ChristopherVR/ooxml/commit/00d83205847b26a985e72456f25e4ea78356ac2b))
- **ui:** Set Field Settings subtotals on PivotTable column fields ([71ae55a](https://github.com/ChristopherVR/ooxml/commit/71ae55a6314eae2ab2e32ebd4fa5e42886e8a70b))
- **ui:** Place PivotTable Values among any number of row fields ([9d3b3df](https://github.com/ChristopherVR/ooxml/commit/9d3b3df483d1276b913e42c9800c4a1668bfb65b))
- **ui:** Categorise the Shapes gallery and move Slide Templates ([e043c1a](https://github.com/ChristopherVR/ooxml/commit/e043c1a11c707277879617f9ae37d8901535c5a3))
- **ui:** Add the Themes and Variants galleries and Designer to Design ([75ec95b](https://github.com/ChristopherVR/ooxml/commit/75ec95b682e017657310bf5dbfc8b6a8a0de5585))
- **pptx:** Keep Slide Templates reachable from every New Slide menu ([be03af6](https://github.com/ChristopherVR/ooxml/commit/be03af63a0ed6c23a79800b500d3d425ea22773f))
- **ui:** Add the shared pptx chart Format task pane ([7cc8761](https://github.com/ChristopherVR/ooxml/commit/7cc8761e3c8f7ea3c55ab54a9760a19a2650960a))
- **ui:** Draw chart element transparency, effects and boxes ([d406438](https://github.com/ChristopherVR/ooxml/commit/d4064386a4e1d802de68fc0d829f887624ebc9cc))

### Bug Fixes

- **svelte:** Translate media and picture inspector labels ([d0bde63](https://github.com/ChristopherVR/ooxml/commit/d0bde63ea46502a316e94f4b795901db20644c17))
- **visio:** End presentation when the editor stops rendering ([e16d93e](https://github.com/ChristopherVR/ooxml/commit/e16d93ee5bb21c655ff30102b1d4d54bced9e12d))
- **visio:** Tidy the phone ribbon and narrow status bar ([32098eb](https://github.com/ChristopherVR/ooxml/commit/32098ebff2992dd305f60caa96d1154336f44226))
- **svelte:** Translate table, text effects and SmartArt inspector labels ([ca38b70](https://github.com/ChristopherVR/ooxml/commit/ca38b708db0399fec7db9f72046296c82587116d))
- **ui:** Translate shared preset catalogue labels ([46661a1](https://github.com/ChristopherVR/ooxml/commit/46661a125e90b91b00f3fa66f584f232bc21a871))
- **ui:** Keep chart Format pane clicks and target marks under capture ([8c47310](https://github.com/ChristopherVR/ooxml/commit/8c473101245fbc5635dc278826064cb8f52b138e))
- **ui:** End the phone chart Format sheet above the bottom bar ([16ea32a](https://github.com/ChristopherVR/ooxml/commit/16ea32a25a3f48537b3445ddab5e943b37a7a804))

### Testing

- **ui:** Group the dates of a PivotTable that has a report filter ([96efdb6](https://github.com/ChristopherVR/ooxml/commit/96efdb67138d46df04cf99c03d8dacdbdc53143e))

## [1.14.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.14.0) - 2026-10-15

### Features

- **ui:** Add a translator for the visio ribbon ([c79d403](https://github.com/ChristopherVR/ooxml/commit/c79d40343b8c503927f43bfb2d089971977baa87))
- **ui:** Fold visio's phone ribbon like word and excel ([871b77f](https://github.com/ChristopherVR/ooxml/commit/871b77fdb53a36bf37450c0e535c96a9cf2b06b2))
- **ui:** Track caret affinity on the print layout selection ([7bed9f4](https://github.com/ChristopherVR/ooxml/commit/7bed9f4f1cc276729888400cb19520c473dab869))
- **ui:** Tab and arrow through table cells on print layout pages ([43d7c81](https://github.com/ChristopherVR/ooxml/commit/43d7c816c8d6fa2003e0fde7753b247d8f25a7f8))
- **ui:** Edit headers and footers in place on print layout pages ([9e985ae](https://github.com/ChristopherVR/ooxml/commit/9e985ae1a29ec3a23d9555d2b5e847bf143c3173))
- **xlsx:** Draw combination, waterfall and histogram charts ([753dea7](https://github.com/ChristopherVR/ooxml/commit/753dea7e9f64cb3641643df907d5faa35612cf11))
- **ui:** Add excel page layout and page break preview views ([8cbb6e5](https://github.com/ChristopherVR/ooxml/commit/8cbb6e573aad3ee27c869e44fff2092578d05ec7))
- **ui:** Add what-if analysis to the excel data tab ([e51f768](https://github.com/ChristopherVR/ooxml/commit/e51f768738bd76d88d3122b2d32b5bd49a2b8cd5))
- **teams:** Add @mentions with a people picker in the composer ([2bb877a](https://github.com/ChristopherVR/ooxml/commit/2bb877a050dae027eb948e6d52b9b068934d927e))
- **teams:** Add an Activity feed derived from the shared chat data ([6f53e8a](https://github.com/ChristopherVR/ooxml/commit/6f53e8ac925ba74f7f4a4b1dec37c5b6849797ff))
- **teams:** Announce new activity with toasts, desktop notifications and sound ([fe29b00](https://github.com/ChristopherVR/ooxml/commit/fe29b006d4830489b19c097290b132a5581ddb98))
- **ui:** Drive powerpoint's options from the shared options dialog ([4ed1085](https://github.com/ChristopherVR/ooxml/commit/4ed1085fbdbb42519cdeb891ca5ce2624db4b1a1))
- **ui:** Open stencil files and collect My Shapes in the visio pane ([fe6312f](https://github.com/ChristopherVR/ooxml/commit/fe6312fa2da5e0dab162acacfc28b3b91fb80bc2))
- **teams:** Add private chats, meetings and a calendar to the client ([a6c2748](https://github.com/ChristopherVR/ooxml/commit/a6c2748426473192a2e16d37d3856f8accc27673))
- **ui:** Add Chat and Calendar apps to the Teams app ([2ddec01](https://github.com/ChristopherVR/ooxml/commit/2ddec01568a2ff8e79fbf9666f0f1eb0941d8cee))
- **ui:** Show a More sheet in the phone bottom bar ([a344495](https://github.com/ChristopherVR/ooxml/commit/a344495a4cb21c38eb70e7a79a96a5aa333f32f2))
- **ui:** Edit nested table cells on print layout pages ([8b2662b](https://github.com/ChristopherVR/ooxml/commit/8b2662b9dc87322311a02d7ec6e9b97164da6280))
- **ui:** Edit footnotes and endnotes on print layout pages ([294dd13](https://github.com/ChristopherVR/ooxml/commit/294dd131bf2701bec09f25ac5e9ca5a033bfc39a))
- **ui:** Select, move and resize floating pictures on pages ([95a0799](https://github.com/ChristopherVR/ooxml/commit/95a0799d9d3f262060a62dec0acf87c4c1141827))
- **docx:** Paginate plain documents incrementally after an edit ([7521712](https://github.com/ChristopherVR/ooxml/commit/7521712eba07913ff90a9205d982cd7a434a95b9))
- **ui:** Draw slicers and add Insert > Slicer with a Slicer tab ([452a351](https://github.com/ChristopherVR/ooxml/commit/452a3510399551fc80cb6f9b1f480217a71ccc0e))
- **ui:** Draw timelines and add Insert > Timeline with a Timeline tab ([c525b8c](https://github.com/ChristopherVR/ooxml/commit/c525b8c83558ba8c23ec0e2c772cae57bd4e26d8))
- **xlsx:** Group PivotTable fields by number ranges ([9a9014f](https://github.com/ChristopherVR/ooxml/commit/9a9014f0728979e09843d7781130e09b45cecfac))
- **docx:** Edit and insert content controls in the editor ([b1f3fce](https://github.com/ChristopherVR/ooxml/commit/b1f3fce94392d32919e1bd716c1cc5c0b7bf8911))
- **ui:** Insert and edit equations from LaTeX in the Word editor ([88b8964](https://github.com/ChristopherVR/ooxml/commit/88b8964bc1ff1509f37889f835dad75762f57268))
- **ui:** Draw and format shapes from Insert > Shapes ([b63e03c](https://github.com/ChristopherVR/ooxml/commit/b63e03c93b3dca7e9bb37946b9a841f7b779358c))
- **ui:** Let pptx hosts replace regions and set capabilities ([fefbde5](https://github.com/ChristopherVR/ooxml/commit/fefbde5c7385b1805d8d4824704fdefe28d591f4))
- **pptx:** Close binding props drift and guard prop parity ([167802e](https://github.com/ChristopherVR/ooxml/commit/167802e036f62e4c0dd23144a45ae1618eefd007))
- **ui:** Let the options dialog host a pptx region body ([76299e0](https://github.com/ChristopherVR/ooxml/commit/76299e01420f280f5881c91e96bbb763c6c4c31e))
- **ui:** Select, move, resize and edit floating shapes on pages ([b31198c](https://github.com/ChristopherVR/ooxml/commit/b31198c0fce3fa4910b5fde333daea3f0fae1ae2))
- **ui:** Recurrence end and this-event edits in the Teams calendar ([88f0c9f](https://github.com/ChristopherVR/ooxml/commit/88f0c9f88bd4129fd8d9bf9cf2219596316a8945))
- **ui:** Group dates, nest row fields and set subtotals per field ([614ac2c](https://github.com/ChristopherVR/ooxml/commit/614ac2c5206fb8b5a7fe538cccbb31ef958d248d))
- **ui:** Add further column fields in the PivotTable settings ([a8d540b](https://github.com/ChristopherVR/ooxml/commit/a8d540b4b5292349cca62ee21476d45352b1513e))
- **ui:** Lay out the PowerPoint Insert tab as Office does ([55aef8a](https://github.com/ChristopherVR/ooxml/commit/55aef8a30fd3ad7eabf0f2c4f1bd2fa3d8b0f49c))
- **ui:** Scale the Insert tab like Office and add the Table grid ([e6f5dcc](https://github.com/ChristopherVR/ooxml/commit/e6f5dcc7f050f184de46af1ed07bed16ff6dc446))

### Bug Fixes

- **ui:** Escape morph selector values against markup injection ([08f3a94](https://github.com/ChristopherVR/ooxml/commit/08f3a94bc1c2916dd80bb5588c109a50005189fe))
- **ui:** Escape the flood colour in the image fill overlay filter ([f2a0bbb](https://github.com/ChristopherVR/ooxml/commit/f2a0bbbe6cb851e2e182a9366fb3611b5045545d))
- **ui:** Sandbox the xlsx print preview and print frames ([f4b87c9](https://github.com/ChristopherVR/ooxml/commit/f4b87c956d49a5cfbffcfc3783175a2ae8f49077))
- **ui:** Strip active content from docx chart svg before printing ([53849cd](https://github.com/ChristopherVR/ooxml/commit/53849cd6ed1225518625dc0292b06013ab226b92))
- **ui:** Refuse markup MIME types when opening OLE payloads in a tab ([4e997c8](https://github.com/ChristopherVR/ooxml/commit/4e997c8975c2f189f8cd1cfccded65920c588de7))
- **ui:** Align page layout rulers and fit the page to narrow screens ([713f952](https://github.com/ChristopherVR/ooxml/commit/713f95291e7dc138f7d41a3fb935606d6546c677))
- **teams:** Place notification toasts clear of the composer and show mentions without @ ([1e46d6d](https://github.com/ChristopherVR/ooxml/commit/1e46d6dc907b72cbe63359ae94cd4648b5e09697))
- **ui:** Ignore edits to locked powerpoint options in the shared dialog ([4e9a0df](https://github.com/ChristopherVR/ooxml/commit/4e9a0df07a2867636f4b62882281df0f55643a31))
- **ui:** Theme the shared options dialog's native controls ([85ad513](https://github.com/ChristopherVR/ooxml/commit/85ad513e509c2df44185ae4c280221790fe4d6b9))
- **ui:** Keep the default colour scheme when tokens cannot resolve ([d34c6ab](https://github.com/ChristopherVR/ooxml/commit/d34c6abd43879aeeadb79169262b8ef7d68c9f68))
- **ui:** Tolerate excel sheets without a view when reading the mode ([6ffb621](https://github.com/ChristopherVR/ooxml/commit/6ffb62192685f0156006077c8398de7c1aa3d452))
- **ui:** Polish the Chat and Calendar apps after a browser pass ([02e5543](https://github.com/ChristopherVR/ooxml/commit/02e5543393713280ab8c941094ef4a282c39ddfc))
- **ui:** Keep the page of an open story editor mounted when scrolling ([7e441d0](https://github.com/ChristopherVR/ooxml/commit/7e441d0567b9e58998454d2478650d84ebf3fadf))
- **xlsx:** Soften slicer and timeline style tints ([5640e20](https://github.com/ChristopherVR/ooxml/commit/5640e20a4345f47e2b6980858c80e37ff13d7f68))
- **ui:** Keep powerpoint ribbon tabs whole in a narrow editor ([604294a](https://github.com/ChristopherVR/ooxml/commit/604294a1b9b9e18abf0bd1c67a39a7aeabe1c473))
- **ui:** Correct visio ribbon translations ([c21a990](https://github.com/ChristopherVR/ooxml/commit/c21a990f83a585593528f65778369f8d02895832))
- **svelte:** Translate the chart section and lead with its title ([1a102b6](https://github.com/ChristopherVR/ooxml/commit/1a102b60aeb7def69f05fd2d5d0b18286467cd46))
- **ui:** Keep unchanged visio guides across renders ([3a4fa26](https://github.com/ChristopherVR/ooxml/commit/3a4fa26acdefc27aaf48f6e6f84a41b27ee47e73))

### Refactor

- **chart:** Move waterfall steps and range into the chart area ([b6fa22a](https://github.com/ChristopherVR/ooxml/commit/b6fa22a987d40b63f3369868083435eba35afa83))
- **chart:** Move number formats, palettes, axis labels, auto title to core ([26bde03](https://github.com/ChristopherVR/ooxml/commit/26bde036faed3663e9a037b8e755e5c517202263))
- **chart:** Move bubble, stock, treemap and sunburst geometry to core ([a465fa6](https://github.com/ChristopherVR/ooxml/commit/a465fa63dfd1f15c67a22a97fa5ed9c97d2965e8))
- **ui:** Draw pptx trendlines and error bars through core fits ([ea36c2b](https://github.com/ChristopherVR/ooxml/commit/ea36c2b29c43d13596829418d96a9c39f095d12e))

### Documentation

- **xlsx:** Record slicers, timelines and number groups ([a397273](https://github.com/ChristopherVR/ooxml/commit/a3972734b2b384365cf13a73d5f475fec47187ee))

### Testing

- **xlsx:** Cover page views in the browser and document them ([cc2eec8](https://github.com/ChristopherVR/ooxml/commit/cc2eec8d9b641d8b1d9673f04e1da61d40580a95))
- **pptx:** Guard chart view models with a golden parity snapshot ([9100a2b](https://github.com/ChristopherVR/ooxml/commit/9100a2b361c764761c51a7a0c113bdd2b89d1453))
- **ui:** Count floating shapes when locating a picture on a page ([ad97f2f](https://github.com/ChristopherVR/ooxml/commit/ad97f2f1c94ef0adc27c93ccc58e622e23a5d782))
- **ui:** Remove the clipboard the word context menu test defines ([260a953](https://github.com/ChristopherVR/ooxml/commit/260a953eabdd657fb744b8c4881d03f51da27a45))
- **ui:** Give the ssr import tests room under load ([ee53704](https://github.com/ChristopherVR/ooxml/commit/ee5370423a0075a8a53c48557baef24d120c7db2))
- **ui:** Unstub the globals the webfont and image tests replace ([d495e75](https://github.com/ChristopherVR/ooxml/commit/d495e75c188d605fd0a483a6dc3632e4b3c65d3c))

### Chores

- **ui:** Drop an unused chart import and clarify the note lookup ([76ed6f1](https://github.com/ChristopherVR/ooxml/commit/76ed6f1bbd263129a0d3950119a8f062ba020d9f))
- Format files touched by the round three merges ([1da72f9](https://github.com/ChristopherVR/ooxml/commit/1da72f9bc3f5bc20adff045c183048b31bc58b37))

## [1.13.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.13.0) - 2026-10-15

### Features

- **ui:** Fit word pages to narrow screens and trim status bars ([920e449](https://github.com/ChristopherVR/ooxml/commit/920e449c6a9c008ef9ec779bfbfd8d49056c3cbd))
- **ui:** Add touch pinch zoom and long-press to the visio editor ([9e6acfd](https://github.com/ChristopherVR/ooxml/commit/9e6acfda8c72415bb4fb6b168243ddefb06a64ff))
- **ui:** Add touch and narrow modes to the shared ribbon ([fa77402](https://github.com/ChristopherVR/ooxml/commit/fa77402f743242ef8c389f0ae0eccc6cd345b1e1))
- **ui:** Add teams mobile navigation with bottom bar and list view ([b68c472](https://github.com/ChristopherVR/ooxml/commit/b68c472459da73dc2d40b3325122f84d619c3194))
- **teams:** Pin and unpin channel messages with a pinned bar ([00a4c60](https://github.com/ChristopherVR/ooxml/commit/00a4c603e4b95be5242ec30257a64e4355bc76c4))
- **teams:** Add do not disturb, status messages and idle away ([e0adea1](https://github.com/ChristopherVR/ooxml/commit/e0adea1e772fd89eaec14c87b4874823d62b0912))
- **ui:** Add pptx table layout tab and review comment navigation ([325ab16](https://github.com/ChristopherVR/ooxml/commit/325ab1613592c633a6d1291ecee7d05478e40485))
- **ui:** Lay out the shared options dialog like powerpoint's ([a999f52](https://github.com/ChristopherVR/ooxml/commit/a999f526af7aac2c4758e421e939ed0738b694f0))
- **ui:** Show word's options in the shared options dialog ([9edec67](https://github.com/ChristopherVR/ooxml/commit/9edec67bb2f6698bccad8ed5fc79115bb9c0c583))
- **ui:** Show excel's options in the shared options dialog ([c5db5ed](https://github.com/ChristopherVR/ooxml/commit/c5db5ed7cf41314bd2e2e5dfef5c9a8d12e1c2fe))

### Bug Fixes

- **ui:** Replace the stale visio position menu reason ([9a0eec3](https://github.com/ChristopherVR/ooxml/commit/9a0eec37c46167ba2fedd090a7f90d989ecedcf6))
- **ui:** Keep the word page counter readable on narrow status bars ([0c4ba89](https://github.com/ChristopherVR/ooxml/commit/0c4ba8985fe4e5f07480baa37e87e58358cce9e2))
- **ui:** Translate the ribbon scroll chevron label ([b894992](https://github.com/ChristopherVR/ooxml/commit/b894992014f0aa21f6922f8a55da6db2b12b122e))
- **ui:** Regenerate the element manifest and tokenise the rail insets ([e39033e](https://github.com/ChristopherVR/ooxml/commit/e39033e5501188393e5dcafcc332338c19491a50))
- **ui:** Place the print caret at the nearest line on any page click ([dc6d0e1](https://github.com/ChristopherVR/ooxml/commit/dc6d0e128b305de8e5b426f6aa40811d6f75b28c))
- **ui:** Put the caret at the nearest text when the bare canvas is pressed ([5f39bad](https://github.com/ChristopherVR/ooxml/commit/5f39bad513bf0ed65581ccb488e10d66241fb674))
- **ui:** Zoom Print Layout once and stop the post-drag scroll jump ([0dba74e](https://github.com/ChristopherVR/ooxml/commit/0dba74e2e359be7f2859ab999585c260aa8b942b))
- **ui:** Match the options dialog footer, size and focus to powerpoint's ([fda0178](https://github.com/ChristopherVR/ooxml/commit/fda01784fd02d6df9fb7ff9b46eba5ed98763d4f))
- **ui:** Lay out print view at once when a document is swapped ([b8df7e4](https://github.com/ChristopherVR/ooxml/commit/b8df7e4d846529bc81b9f58055111dc519ae0b09))

### Refactor

- **ui:** Split visio pointer gestures and test touch hit tolerance ([260da9f](https://github.com/ChristopherVR/ooxml/commit/260da9fca8d387f7a108b244086621e4b9b56701))
- **ui:** Build visio's options categories from the shared ones ([559300d](https://github.com/ChristopherVR/ooxml/commit/559300dfcd5bb0259c0a185be3cf9174a634db58))

### Testing

- **ui:** Format the options dialog test ([1e49d9e](https://github.com/ChristopherVR/ooxml/commit/1e49d9ec330de11fb73e29527bbb63fd885d7873))

## [1.12.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.12.3) - 2026-10-14

### Bug Fixes

- **ui:** Translate swatch, style and scheme names in pptx menus ([#83](https://github.com/ChristopherVR/ooxml/issues/83)) ([bd2908c](https://github.com/ChristopherVR/ooxml/commit/bd2908c03147486699378b99eccbba6cbd5b8efd))
- **ui:** Draw the table background and lines of Themed Styles ([#76](https://github.com/ChristopherVR/ooxml/issues/76)) ([8ea2382](https://github.com/ChristopherVR/ooxml/commit/8ea2382e8654a12e5f8f48d1658c8e872b7c9cc0))

## [1.12.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.12.2) - 2026-10-14

### Performance

- **docx:** Cache review data during caret updates ([e03f8c8](https://github.com/ChristopherVR/ooxml/commit/e03f8c82fdb7418e84bc0c041139e969c1633e17))

## [1.12.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.12.1) - 2026-10-14

### Bug Fixes

- **ui:** Restore ribbon layout and stabilize browser checks ([cba6254](https://github.com/ChristopherVR/ooxml/commit/cba625414fec57c00fa929d19ff8f4337af9a4f5))
- **pptx:** Commit inline edits and suppress bookmark shortcuts ([fea149f](https://github.com/ChristopherVR/ooxml/commit/fea149fff0444996b68d9c869d5209acdc9581ea))
- **pptx:** Close outline view and format background on escape ([8b837d7](https://github.com/ChristopherVR/ooxml/commit/8b837d71ee66588e7912a958c891c31e4e19868a))

## [1.12.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.12.0) - 2026-10-14

### Features

- **ui:** Align word excel and visio toolbar surfaces ([9decf56](https://github.com/ChristopherVR/ooxml/commit/9decf563e3c58be4fd7c767a4a459fad3a45029f))

### Bug Fixes

- **ui:** Restore native touch dragging across office editors ([6dc56a1](https://github.com/ChristopherVR/ooxml/commit/6dc56a1ba920b230d2a2d23572378305e74fe48c))
- **ui:** Correct mobile interaction test fixtures ([14dd76f](https://github.com/ChristopherVR/ooxml/commit/14dd76f4e5c2f988b0d145962523a564702201f1))

### Performance

- **docx:** Reduce typing and print layout work ([5b06c49](https://github.com/ChristopherVR/ooxml/commit/5b06c49ece0ecb00bd24c40db9df6ac7777e3525))

### Testing

- **docx:** Cover native table keeping controls and history ([ccefed0](https://github.com/ChristopherVR/ooxml/commit/ccefed0e453d1b880bd70d0f6f57d75fca2300c9))

## [1.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.11.0) - 2026-10-13

### Features

- **ui:** Expose existing visio field editing in the dialog ([0a66e1c](https://github.com/ChristopherVR/ooxml/commit/0a66e1c00a30f6ca5609ae51c3caeef36bb6a942))
- **xlsx:** Configure cached report filter selections ([993a5a5](https://github.com/ChristopherVR/ooxml/commit/993a5a5922656ccf90f8eece099a804200a7bc43))
- **ui:** Customize inspector startup and deck card visibility ([ada4979](https://github.com/ChristopherVR/ooxml/commit/ada49799906e5ed99159b1f326ae0cb1c737017e))
- **ui:** Configure nested pivot report filters ([6b3ec8a](https://github.com/ChristopherVR/ooxml/commit/6b3ec8af611429ce8bf75d7d0ef91ed2eae574ec))

### Bug Fixes

- **pptx:** Honor bounded native visibility timing ([a9a70ee](https://github.com/ChristopherVR/ooxml/commit/a9a70ee8c87abfb32ab3d6999c633073bf5e3ddd))
- **visio:** Restrict existing field choices to local sources ([4b718d5](https://github.com/ChristopherVR/ooxml/commit/4b718d5d178485377044635f9f110d583aabdfe0))
- **ui:** Defer title bar search hooks until rendering ([8a78d7d](https://github.com/ChristopherVR/ooxml/commit/8a78d7d082b4f54f2ff30558abc0463160f5b47a))
- **pptx:** Separate inherited paragraph spacing from direct values ([0c23aac](https://github.com/ChristopherVR/ooxml/commit/0c23aac22831cff4dd4a7dcce79d48ffdaab27b4))
- **ui:** Describe measured pivot report filter limits ([e3adfc8](https://github.com/ChristopherVR/ooxml/commit/e3adfc800a994de92d717bcc8cfa3d5aa62be0d4))
- **ui:** Open Visio page setup from context menu ([9ba68d4](https://github.com/ChristopherVR/ooxml/commit/9ba68d4fb3c2e449bc1ac50ac0e8fa215f652327))
- **pptx:** Apply explicit line spacing over inherited paragraphs ([aad8c3d](https://github.com/ChristopherVR/ooxml/commit/aad8c3deba0eb8d4034b208e732136a5fc24cc92))
- **ui:** Declare and document select reapply metadata ([820df4b](https://github.com/ChristopherVR/ooxml/commit/820df4b5130a893b11e23cce63453437e53c72df))

### Refactor

- **pptx:** Move native effect timing decisions into core ([61e030a](https://github.com/ChristopherVR/ooxml/commit/61e030a0ae01032d36da6211577bf340187052c8))
- **pptx:** Share font and whole-text edits in core ([94be138](https://github.com/ChristopherVR/ooxml/commit/94be138efc09b3eb881436eb07be54af0460fb45))
- **pptx:** Move paragraph and run style scope into core ([3ba3c32](https://github.com/ChristopherVR/ooxml/commit/3ba3c321af80efed2da4c6d58a377070c59b7c07))
- **pptx:** Move paragraph geometry cascade into core ([2dfc204](https://github.com/ChristopherVR/ooxml/commit/2dfc204f3ae6a84fed476073b3aefae261ab8d6b))

### Testing

- **docx:** Verify two-row nested print workflows ([d4514b9](https://github.com/ChristopherVR/ooxml/commit/d4514b9eca4d70fbd032747e5e477fb54782a575))
- **pptx:** Preserve inherited spacing through core body edits ([29c3b46](https://github.com/ChristopherVR/ooxml/commit/29c3b469141f3d338cfc2f8af44aea80f1963807))
- **docx:** Verify native three-row print workflows ([b2414f7](https://github.com/ChristopherVR/ooxml/commit/b2414f77b1bac171f73948f0aec8b6a173888d1d))
- **docx:** Verify structural nested row print workflows ([b269d5b](https://github.com/ChristopherVR/ooxml/commit/b269d5bd94bff77850327e4ca9bc3514f2061430))
- **ui:** Assert measured pivot help bounds ([51e7641](https://github.com/ChristopherVR/ooxml/commit/51e76418c8428a3101d93a0d3f24df193bbf05ec))

### Dependencies

- **deps:** Update production dependencies ([bbd7b53](https://github.com/ChristopherVR/ooxml/commit/bbd7b530c7a15ae48c0c0a2ff4ea7dcdfe2aa9d3))

## [1.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.10.0) - 2026-10-13

### Features

- **ui:** Configure multiple pivot value fields ([eede3cb](https://github.com/ChristopherVR/ooxml/commit/eede3cb1b058435cac114e716db834ffe5757685))
- **ui:** Enable multi-measure pivot report layouts ([bf559ec](https://github.com/ChristopherVR/ooxml/commit/bf559ec8eb746c7b3a1d1869d04e0a4a51467c94))
- **ui:** Expose pivot values axis settings ([9a6164f](https://github.com/ChristopherVR/ooxml/commit/9a6164f7e0fa3ed23b337a601eba0524c4921323))
- **ui:** Add a Size group with Crop to the Picture Format tab ([58f5906](https://github.com/ChristopherVR/ooxml/commit/58f5906b157cf2503b9348f671da76c591117cc6))
- **ui:** Enable compact and outline pivot row values ([87535e3](https://github.com/ChristopherVR/ooxml/commit/87535e36cbf34ff04e0811d2db8ab70f15268580))
- **pptx:** Support native whole-shape fixed opacity ([7b0372e](https://github.com/ChristopherVR/ooxml/commit/7b0372ed918da963bf662a302334e68ccae972e2))
- **xlsx:** Author nested values rows in tabular reports ([fc94245](https://github.com/ChristopherVR/ooxml/commit/fc94245e3f5f2caf6529a2daabf4f0e25229c47e))
- **xlsx:** Configure nested row values in all report layouts ([f85cf7d](https://github.com/ChristopherVR/ooxml/commit/f85cf7d8c2580d5b4bc1b0fb8a0451efe577dc9a))
- **xlsx:** Configure between-field values placement ([07357bd](https://github.com/ChristopherVR/ooxml/commit/07357bde39824b7f433be2d6b7e7529b1ed041b0))
- **xlsx:** Configure values before row fields ([4f33bd0](https://github.com/ChristopherVR/ooxml/commit/4f33bd0d2e27dd113ef21aeead69b8940a70b8bb))

### Bug Fixes

- **pptx:** Paint animated picture frames above their images ([55ac6e8](https://github.com/ChristopherVR/ooxml/commit/55ac6e8d9ae5b4c74d0f1bd18b783864c9d446c1))
- **docx:** Paint nested table frames in print layout ([0415699](https://github.com/ChristopherVR/ooxml/commit/04156990666eb0a9f7b449c78266000578ea3797))
- **docx:** Align nested print text with cell frames ([66a9030](https://github.com/ChristopherVR/ooxml/commit/66a9030394475733f58f06541206274e27652c15))
- **docx:** Reserve measured nested table border insets ([d59a6ea](https://github.com/ChristopherVR/ooxml/commit/d59a6ea69bad31c395f58caed8160ebac082209f))
- **docx:** Measure parallel table continuation bottoms ([854baa9](https://github.com/ChristopherVR/ooxml/commit/854baa92664b927016425e8b1edaf7148d7d387b))
- **pptx:** Animate shape backgrounds independently of text ([1c2568b](https://github.com/ChristopherVR/ooxml/commit/1c2568b9fc5712ae34b9e0a11f530d4b298eb8a7))
- **pptx:** Preserve background paint colors and whole opacity ([afd6e3b](https://github.com/ChristopherVR/ooxml/commit/afd6e3b5e372a5d05c723e1cdb55c6c001f241dc))
- **ui:** Keep spaces and line breaks in a wrap="none" text body ([12297d1](https://github.com/ChristopherVR/ooxml/commit/12297d13787c6230e406ab52d53c07365bcae185))
- **docx:** Align asymmetric nested borders and paint layers ([7540cb1](https://github.com/ChristopherVR/ooxml/commit/7540cb1e6224298dec801134537512383aee007b))
- **docx:** Reserve ordinary table border occupancy ([b7c904e](https://github.com/ChristopherVR/ooxml/commit/b7c904edc474c2704075a97ad029890c42b46d7c))
- **pptx:** Preserve native after-state and honor explicit clears ([aed6a6d](https://github.com/ChristopherVR/ooxml/commit/aed6a6d03410a3487589edfa6f57bde243885a45))
- **pptx:** Number slide-number fields from the deck's firstSlideNum ([ec9b18d](https://github.com/ChristopherVR/ooxml/commit/ec9b18da409c971d08491b612db228fa32608c8b))
- **pptx:** Drop cleared cell fills and borders when the style changes ([99dbeba](https://github.com/ChristopherVR/ooxml/commit/99dbebabe7fd885998c52360610781e10ad3bca4))
- **ui:** Match table style previews to the table's style options ([2fcf53c](https://github.com/ChristopherVR/ooxml/commit/2fcf53c1eb19488b0a7873761a43b9df51532e01))
- **ui:** Apply a picked font family to the whole text box ([5c20e49](https://github.com/ChristopherVR/ooxml/commit/5c20e4945a8b35bf68169715f3f4bd926ecfac86))

## [1.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.9.0) - 2026-10-13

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

- **ui:** Round the table cell panel numbers for display ([#65](https://github.com/ChristopherVR/ooxml/issues/65)) ([964a96f](https://github.com/ChristopherVR/ooxml/commit/964a96f3c9c04e5bb186b1459d9089d8e6cf06ee))
- **docx:** Paginate footnotes referenced inside body tables ([e137736](https://github.com/ChristopherVR/ooxml/commit/e137736a5c11cc791f4a02da87e3f517205de1e4))
- **docx:** Retain cell padding when splitting table footnotes ([0e36444](https://github.com/ChristopherVR/ooxml/commit/0e36444a381f527d8cd03729e7bedd079ef3d29e))
- **docx:** Paginate nested table notes and guard source structure ([f67b8c3](https://github.com/ChristopherVR/ooxml/commit/f67b8c3491464230a3f8fd9dddf7654615d37af5))
- **ui:** Paint picture frames and shadows across bindings ([#69](https://github.com/ChristopherVR/ooxml/issues/69)) ([c012f08](https://github.com/ChristopherVR/ooxml/commit/c012f08aa95ca069f2164f9f50e15208a793ba8e))
- **pptx:** Handle opaque share origins and clean up dialog tests ([2c73b55](https://github.com/ChristopherVR/ooxml/commit/2c73b55ed37381c6b7f51cefe72bd2439d5e03af))

### Testing

- **docx:** Isolate alignment history from jsdom scrolling ([dd8c521](https://github.com/ChristopherVR/ooxml/commit/dd8c521407e97c21ee3273bd1002bef70c3652ee))

### Chores

- **deps-dev:** Bump the development-minor-and-patch group across 1 directory with 3 updates ([#60](https://github.com/ChristopherVR/ooxml/issues/60)) ([630adbb](https://github.com/ChristopherVR/ooxml/commit/630adbb3aa8d0a22007233ae64b999edf559115c))

## [1.8.5](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.8.5) - 2026-10-13

### Bug Fixes

- **ui:** Apply line spacing and indent over a paragraph's own a:pPr ([#62](https://github.com/ChristopherVR/ooxml/issues/62)) ([d8a24e6](https://github.com/ChristopherVR/ooxml/commit/d8a24e6740d773e4e4c49c8089f7ca4db20b3b3b))
- **ui:** Give a shape with no line a default width on outline colour ([#67](https://github.com/ChristopherVR/ooxml/issues/67)) ([2db8c24](https://github.com/ChristopherVR/ooxml/commit/2db8c2451264edc18a0c79d8a62fbd268fee6111))

## [1.8.4](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.8.4) - 2026-10-11

### Testing

- **ui:** Clear the text selection between test files ([abb829f](https://github.com/ChristopherVR/ooxml/commit/abb829f2e3a4e6ff0a99a9023012d1d3ad0d8b51))
- **ui:** Measure the autofit clone against the body it started with ([0336f59](https://github.com/ChristopherVR/ooxml/commit/0336f5963f4422e405cd7a4ad4206ad395643949))
- **ui:** Compare body children to the starting count in two more tests ([cd39154](https://github.com/ChristopherVR/ooxml/commit/cd3915465a0192b2a6fa1dafde17a77d63c31316))

## [1.8.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.8.3) - 2026-10-11

### Bug Fixes

- **ui:** Refresh the Layouts gallery when the layout library loads ([817daaf](https://github.com/ChristopherVR/ooxml/commit/817daaf54f1f58d8d7b6a44d1c65ddeecb17591a))
- **ui:** Do not offer a page the autosave snapshot it wrote itself ([e6b2e1a](https://github.com/ChristopherVR/ooxml/commit/e6b2e1a42c58b349a33e8cc17e77918ae96373c4))

### Testing

- **ui:** Keep each DOM environment and test state in its own worker ([6d52bec](https://github.com/ChristopherVR/ooxml/commit/6d52bec41343129aa621e11e173fe3c706e82b6e))

### Styling

- Fix the oxfmt and oxlint warnings outside the viewers ([cd66f32](https://github.com/ChristopherVR/ooxml/commit/cd66f324a45aad1d9bd680d1518f0dbe8baf8fc3))

## [1.8.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.8.2) - 2026-10-11

### Bug Fixes

- **ui:** Let bridged themes re-derive the tokens that read them ([531dae6](https://github.com/ChristopherVR/ooxml/commit/531dae6f2fe1cf31894d54b46df31a1de934d954))
- **ui:** Keep visio drag previews until the source edit settles ([a004a29](https://github.com/ChristopherVR/ooxml/commit/a004a292913c4ec63fe6aa6e21196c36eeef9dff))

## [1.8.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.8.1) - 2026-10-10

### Testing

- **ui:** Give jsdom viewer tests time to settle under parallel load ([239f9ab](https://github.com/ChristopherVR/ooxml/commit/239f9abf933d35fe13220acc248c6bffd2464715))
- **ui:** Share workers across files and run one vitest process ([0c7a8e5](https://github.com/ChristopherVR/ooxml/commit/0c7a8e5aa0998d79c5fe6224264a5035a54dc773))

## [1.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.8.0) - 2026-10-10

### Features

- **ui:** Let a host add ribbon tabs to the Visio, Excel and Word UI ([101c552](https://github.com/ChristopherVR/ooxml/commit/101c552196d3b9e2befa280b8ed795e4cf8a04b8))
- **visio:** Match Visio's ribbon tabs and title bar layout ([f57ee8e](https://github.com/ChristopherVR/ooxml/commit/f57ee8e649314514faf7f7656cdb7ca719967eea))
- **visio:** Show Quick Styles, Themes and Variants inline in the ribbon ([30baa65](https://github.com/ChristopherVR/ooxml/commit/30baa655815a974c41c5947e51d9809f3939ef40))
- **visio:** Collapse ribbon groups into buttons in a narrow window ([a9fd1a1](https://github.com/ChristopherVR/ooxml/commit/a9fd1a1b343068cca5436a0c05539ccd9b3419dc))
- **ui:** Add office-ui-color-grid, Office's colour picker body ([6d8a8aa](https://github.com/ChristopherVR/ooxml/commit/6d8a8aaa9d9aedd74428b8d37e56286896d9ca05))
- **visio:** Add Office's colour picker and a Format Shape task pane ([021f43b](https://github.com/ChristopherVR/ooxml/commit/021f43bb4267b4022cd7b771d03aadf2279a6d55))
- **visio:** Add AutoConnect arrows with a Quick Shapes mini toolbar ([55c5f4b](https://github.com/ChristopherVR/ooxml/commit/55c5f4bb7652d7f3ea70515357ab4815b8461b72))
- **visio:** Show the drawing's own stencils in the Shapes window ([913edfa](https://github.com/ChristopherVR/ooxml/commit/913edfa639320bb7c5eb0eb6dea91c794dc1e999))
- **visio:** Offer resize, move, rotate and formatting on stencil shapes ([6795c0e](https://github.com/ChristopherVR/ooxml/commit/6795c0ed6106f781178a49aecefd687993998479))
- **ribbon:** Add a core area for the ribbon add-in tab descriptor ([7b2fa48](https://github.com/ChristopherVR/ooxml/commit/7b2fa48d2562d7483e03acf573e74404342b8f2a))
- **visio:** Make ribbon add-in tabs a prop and event of every binding ([6e6a157](https://github.com/ChristopherVR/ooxml/commit/6e6a157bbced977145d428e2ca01168e0a413deb))
- **docx:** Make ribbon add-in tabs a prop and event of every binding ([819c1a3](https://github.com/ChristopherVR/ooxml/commit/819c1a38c2beb9605676d29994b71a7a6f7e4a15))
- **xlsx:** Make ribbon add-in tabs a prop and event of every binding ([691f553](https://github.com/ChristopherVR/ooxml/commit/691f5531b9f5b4a5a5ac0645b43c8c0fc55be5d8))
- **ui:** Add the shared pieces of PowerPoint ribbon add-in tabs ([70a3376](https://github.com/ChristopherVR/ooxml/commit/70a3376eaf1cc1bdbf1208baa626e2a850318261))
- **visio:** Draw line jumps and toggle them from Design > Connectors ([842ddbb](https://github.com/ChristopherVR/ooxml/commit/842ddbb2f64602a3c201678d73bb01aa45cfd9d7))
- **visio:** Add the Ruler & Grid dialog, saved to the page ([f6646a8](https://github.com/ChristopherVR/ooxml/commit/f6646a84815af9148b7e18351eb4b2488b47d6d4))
- **visio:** Add the Snap & Glue dialog, saved to the drawing ([f96c927](https://github.com/ChristopherVR/ooxml/commit/f96c927906a6e4d6872b4667439726460d91dd61))
- **visio:** Insert a horizontal legend from Data > Insert Legend ([92ac505](https://github.com/ChristopherVR/ooxml/commit/92ac5055f1325d1bff1472d822d31d027d80455c))
- **visio:** Edit stencil groups and their parts in the viewer ([977bc39](https://github.com/ChristopherVR/ooxml/commit/977bc397b2255bfc8e10462dadfec63544a3816c))
- **visio:** Measure text in the edit worker, grow the editing frame ([e54f715](https://github.com/ChristopherVR/ooxml/commit/e54f715afe410b209e2d2c01bfc0d68089c4a177))
- **visio:** Offer glue and end handles on stencil shapes and connectors ([7d815b9](https://github.com/ChristopherVR/ooxml/commit/7d815b9f29508f5427a70abcab7728d9a57a785d))
- **visio:** Drop the Dynamic connector from the Document Stencil ([93eb00a](https://github.com/ChristopherVR/ooxml/commit/93eb00ae70b5ffd830c7644a1910fac39faf7b68))
- **visio:** Offer whole-shape commands on stencil shapes ([4734035](https://github.com/ChristopherVR/ooxml/commit/4734035524b0cac0f084dab62db406d2d01e3f07))
- **visio:** Pick theme colours that follow the page theme ([d29c9c7](https://github.com/ChristopherVR/ooxml/commit/d29c9c7b8ae343821db3461ca55af2283d6a19ef))
- **ui:** Add office-ui-color-custom, the Colors dialog's Custom tab ([ae061fd](https://github.com/ChristopherVR/ooxml/commit/ae061fd4add660a2c21db5f2c2ffcd15b3b5d975))
- **visio:** Put patterns, line ends and effects in Format Shape ([bae5aa8](https://github.com/ChristopherVR/ooxml/commit/bae5aa8739754f26fccd429d34224f8f68766368))
- **visio:** Drop stencil shapes as master instances in the editor ([d9f1a96](https://github.com/ChristopherVR/ooxml/commit/d9f1a96ddc6e13daf9853c43e7475116a090e445))
- **visio:** Offer built-in shapes in Change Shape on stencil shapes ([e8de13f](https://github.com/ChristopherVR/ooxml/commit/e8de13f6e4500e7312ab39f2d80269a1ec052fff))

### Bug Fixes

- **pptx:** Keep the browser's image drag out of picture moves ([817a36a](https://github.com/ChristopherVR/ooxml/commit/817a36a1eae21a48e149ee5459597577dd2cdf22))
- **ui:** Keep add-in panels when only their callbacks change ([2ff04e4](https://github.com/ChristopherVR/ooxml/commit/2ff04e4295d102cb9ad1e04cfe3f330aaad26a3f))
- **ui:** Draw add-in commands in editors that never registered them ([deb027d](https://github.com/ChristopherVR/ooxml/commit/deb027dbaabbe087b488ecef68499cd0e37d7919))
- **ui:** Honour c:dispBlanksAs in combo line series ([#45](https://github.com/ChristopherVR/ooxml/issues/45)) ([00fd4b2](https://github.com/ChristopherVR/ooxml/commit/00fd4b2a5268974ee19d4f9810d421af161666aa))

### Refactor

- **visio:** Put the External Data window on the shared task pane ([a9c094a](https://github.com/ChristopherVR/ooxml/commit/a9c094a939a110ea31b0feae0b5c2ff7a2a9a58b))
- **geometry:** Move the orthogonal connector router out of pptx ([7628894](https://github.com/ChristopherVR/ooxml/commit/7628894c847d098846b7250e8cf7cfee0b8e1ecd))
- **ui:** Move Excel and Word colour pickers onto the shared grid ([ab332b6](https://github.com/ChristopherVR/ooxml/commit/ab332b6ed7a4b80bc5016de05efb3fad694c85de))

### Documentation

- **visio:** Format the Visio and ooxml-ui READMEs ([cd76ee2](https://github.com/ChristopherVR/ooxml/commit/cd76ee27e0961385949517e7e95a8405aecbcf35))
- **ui:** Describe ribbon add-in tabs as they now work in every editor ([fd056a8](https://github.com/ChristopherVR/ooxml/commit/fd056a85965d1d6a84de4ba3c880b67237632ed8))

### Testing

- **visio:** Align stencil-instance tests with the merged behaviour ([1f184fd](https://github.com/ChristopherVR/ooxml/commit/1f184fde8172da3c5fee2d204b401a11e57633b7))
- **visio:** Give the effects preset walk a longer timeout ([a0fa1f2](https://github.com/ChristopherVR/ooxml/commit/a0fa1f2b27a745b5b70acabc70d18bb3bd312b1b))
- **ui:** Run the ui suite on happy-dom by default ([f805e22](https://github.com/ChristopherVR/ooxml/commit/f805e22a365bd2b9493efc3a835e2ef1fa89681c))

### Styling

- **visio:** Format the ribbon overflow files ([235b8f0](https://github.com/ChristopherVR/ooxml/commit/235b8f0fbb7853e240c15a84d30d3416689f0c38))
- Apply oxfmt to files drifted from the formatter ([daeabf2](https://github.com/ChristopherVR/ooxml/commit/daeabf26125af866f90359ac8a5716234d5b8b36))

## [1.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.7.0) - 2026-10-10

### Features

- **geometry:** Share arrow-key nudges and Shift angle snapping ([a839871](https://github.com/ChristopherVR/ooxml/commit/a8398713b97bcc9a193e6bd85aba51c55066eba8))
- **visio:** Nudge with arrow keys and snap moves to the grid ([efacb75](https://github.com/ChristopherVR/ooxml/commit/efacb75c896f64a7252b9200c5e0e0d4ba0f13e9))
- **ui:** Add office-ui-task-pane and a plain tab strip variant ([8fdee5a](https://github.com/ChristopherVR/ooxml/commit/8fdee5af4f5f7f62dd77bb8974e8312d6900cb58))
- **visio:** Match Visio's task panes, status bar and in-place text ([c7c0106](https://github.com/ChristopherVR/ooxml/commit/c7c010697f52b2b2e2b580cf1914279c1e99a127))
- **visio:** Add an Office Theme for the status bar and finish its chrome ([60a8b51](https://github.com/ChristopherVR/ooxml/commit/60a8b51710832eaac158248677da4d3dadeb0052))
- **visio:** Edit formatted, field and partial text of stencil shapes ([2779656](https://github.com/ChristopherVR/ooxml/commit/27796562ef728a6be884967e9ed84323c480c16b))
- **visio:** Give the editor Visio's title bar and Office Theme: Black ([9f14793](https://github.com/ChristopherVR/ooxml/commit/9f14793f3dc0bd605454352a858b489c2c59dbbd))
- **visio:** Add Layer Properties as Visio's dialog, saved to the drawing ([8091265](https://github.com/ChristopherVR/ooxml/commit/809126590cbae8e7e41c80e3261754fe2afbb0ee))

## [1.6.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.6.2) - 2026-10-09

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

## [1.6.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.6.1) - 2026-10-09

### Bug Fixes

- **pptx:** Paint the outline gradient of chart line series ([#41](https://github.com/ChristopherVR/ooxml/issues/41)) ([158d44b](https://github.com/ChristopherVR/ooxml/commit/158d44bd79582591697e9d6ef8ccc5311dc6d1f4))

## [1.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.6.0) - 2026-10-09

### Features

- **ui:** Add visio presentation mode ([7ef7441](https://github.com/ChristopherVR/ooxml/commit/7ef7441dcaa50bd97632ecf42d7a1bbaa221c0ba))
- **ui:** Enable visio freeform, pencil and arc drawing tools ([1e38ad9](https://github.com/ChristopherVR/ooxml/commit/1e38ad97a81a1f1ec023922835d501e1f7543ba2))
- **ui:** Enable the visio change shape gallery ([65b3219](https://github.com/ChristopherVR/ooxml/commit/65b32194f83ba875649898ec066b847dfc353a4a))
- **ui:** Enable format painter and change case in the visio ribbon ([55395f7](https://github.com/ChristopherVR/ooxml/commit/55395f7b12d272039a9ae5269ce65d3d13a8c75a))
- **ui:** Enable visio quick styles gallery and shadow effects ([d485ce2](https://github.com/ChristopherVR/ooxml/commit/d485ce2714783c770d81f47f55e9eb83b8f90ba7))
- **ui:** Enable visio insert pictures, link and screentip ([d4a01ad](https://github.com/ChristopherVR/ooxml/commit/d4a01ad4e80333607c04a5a97fa6b6a7926f2fa3))
- **ui:** Enable visio group and ungroup commands ([82f79c7](https://github.com/ChristopherVR/ooxml/commit/82f79c77e7e5cd2636c53dc1a4f442e80c02f154))
- **ui:** Enable the visio connector tool with glue target feedback ([2614be1](https://github.com/ChristopherVR/ooxml/commit/2614be14dfb949eebc9e11e8a04e0f4075c7186d))
- **ui:** Add visio page setup, backgrounds and page breaks ([d64077d](https://github.com/ChristopherVR/ooxml/commit/d64077d54f52b78d8b8249bc3e1011bcb0620dd7))
- **ui:** Add visio themes, variants, effects and the format shape pane ([397cf6f](https://github.com/ChristopherVR/ooxml/commit/397cf6f7b295d2703f5df3d6b976e613b46a372d))
- **ui:** Enable visio comments, reports, diagram checks and subprocess ([6d03f65](https://github.com/ChristopherVR/ooxml/commit/6d03f65939a9788b7bdf5f22c8f4b663e01c9a57))
- **ui:** Add visio more shapes, quick shapes, containers and callouts ([d115659](https://github.com/ChristopherVR/ooxml/commit/d1156595cf5685d8154718af3452d19e7e51e568))
- **ui:** Enable the visio data tab with import, linking and data graphics ([fc88751](https://github.com/ChristopherVR/ooxml/commit/fc887514fc44310a895f4183fb903be415e951a6))
- **ui:** Add visio connection points, point glue and connector styles ([53fdb86](https://github.com/ChristopherVR/ooxml/commit/53fdb86c3b6d99b73bc28346a148b1e7f40a5873))
- **ui:** Enable visio layout, layers, select by type, guides and pdf ([b278a33](https://github.com/ChristopherVR/ooxml/commit/b278a339ca7904195ad8382f8ad2c8e5f62a4833))
- **ui:** Add visio text dialog, text block tool, symbol and field ([a510104](https://github.com/ChristopherVR/ooxml/commit/a5101049323feba94182e5802b2de399ba2f019a))

### Bug Fixes

- **ui:** Make dropped visio shapes visible and never lose a drop ([fa2f36e](https://github.com/ChristopherVR/ooxml/commit/fa2f36e9c7be0c54f5649d30c0d08183b81c5ccf))
- **visio:** Show one colour rule when every value is equal ([00bc35c](https://github.com/ChristopherVR/ooxml/commit/00bc35c94781e428bca99820aca216d7030cf73e))
- **ui:** State the visio AutoConnect limit precisely ([89ac6fd](https://github.com/ChristopherVR/ooxml/commit/89ac6fd4803928ca5b4fa9e3df763d36e51970d6))
- **ui:** Keep visio text dialogs hidden and the text block overlay clear ([13eb01d](https://github.com/ChristopherVR/ooxml/commit/13eb01d47ce0147a000506cf21eeb121ac8606bd))
- **ui:** Size the symbol picker in em and drop unused visio ribbon helpers ([d4b4c11](https://github.com/ChristopherVR/ooxml/commit/d4b4c113611809a2164024f1df23964f3ea838af))
- **pptx:** Follow slide links outside slide shows ([#38](https://github.com/ChristopherVR/ooxml/issues/38)) ([f3e99cb](https://github.com/ChristopherVR/ooxml/commit/f3e99cb2d4faaefbfbb8e8c3a130744665f9be3c))

### Testing

- **ui:** Expect browser spelling and a disabled thesaurus in review ([bdc9575](https://github.com/ChristopherVR/ooxml/commit/bdc9575ec73d2b3b46f95ca2efaaee31d46abb16))

## [1.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.5.0) - 2026-10-09

### Features

- **ui:** Enable every master in the visio shapes window ([5066db2](https://github.com/ChristopherVR/ooxml/commit/5066db2dba537952c8c282161b924b3e92d2c85b))

### Bug Fixes

- **pptx:** Keep exact line spacing when a line holds a larger run ([6b8fd6a](https://github.com/ChristopherVR/ooxml/commit/6b8fd6a42dee5e0c879a98e3e945bf01d9b2bc5e))

## [1.4.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.4.1) - 2026-10-08

### Bug Fixes

- **ui:** Restore CI after the Visio find and replace changes ([f0ca01d](https://github.com/ChristopherVR/ooxml/commit/f0ca01d6618346cee74b723cfb9cb16f61eb1cb3))
- **ui:** Keep a folded ribbon group open for popup buttons ([88a9d78](https://github.com/ChristopherVR/ooxml/commit/88a9d78d5f3188c5b725d9c5baa0cd6568c954e2))
- **ui:** Restore only the device-pixel var after an export style read ([01c157b](https://github.com/ChristopherVR/ooxml/commit/01c157b4c5ec2f4248216368ef2e20b8bc282dd5))
- **xlsx:** Correct table, subtotal, save and sheet protection behavior ([#32](https://github.com/ChristopherVR/ooxml/issues/32)) ([af31ec6](https://github.com/ChristopherVR/ooxml/commit/af31ec670c229eabb8515e04bacf9f2c277ef053))
- **ui:** Keep table resize handles off merged cells ([e8b99ee](https://github.com/ChristopherVR/ooxml/commit/e8b99ee588ecd856fd4f201a96262c4a62637aef))
- **ui:** Keep morph twins from stealing in-place wheel wedges ([cd1df51](https://github.com/ChristopherVR/ooxml/commit/cd1df5149446afb5b790bc744cbf51d50e5b01b0))
- **visio:** Resolve open code-scanning alerts ([a6bb188](https://github.com/ChristopherVR/ooxml/commit/a6bb188c4da9285a09589f6716b112aee82edb8b))

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

### Testing

- **ui:** Silence expected lit and jsdom canvas warnings ([47deb26](https://github.com/ChristopherVR/ooxml/commit/47deb26c4830af0804c59a2336020e6c14170690))

## [1.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.4.0) - 2026-10-08

### Features

- **visio:** Enable source-backed formatting and shape ordering ([c39f7be](https://github.com/ChristopherVR/ooxml/commit/c39f7bee397d27afa31155a96c01997122402773))
- **visio:** Enable multi-selection formatting and arrangement ([fb70098](https://github.com/ChristopherVR/ooxml/commit/fb70098a2b100d6ec37cd091acd618c91477cfb2))
- **visio:** Enable rich formatting and source duplication ([d50e388](https://github.com/ChristopherVR/ooxml/commit/d50e388f9190809d6a860894663cdbf774ca4dca))
- **visio:** Enable source-backed shape clipboard ([2c13c1f](https://github.com/ChristopherVR/ooxml/commit/2c13c1f39998cf37e83d3949a6685f84f4b16e4d))
- **visio:** Enable new drawings and pointer selection gestures ([75ac409](https://github.com/ChristopherVR/ooxml/commit/75ac409e5e67c23203c765d3aa472b6817853090))
- **visio:** Enable resize handles and size and position pane ([7601406](https://github.com/ChristopherVR/ooxml/commit/76014064de44defbf80208cd0fab1f33ef17c00b))
- **visio:** Enable text tools and atomic drawing creation ([b8376f2](https://github.com/ChristopherVR/ooxml/commit/b8376f2575f2e594a713456d820bfb64e5048483))
- **visio:** Enable shared fill and line properties ([9ae72a0](https://github.com/ChristopherVR/ooxml/commit/9ae72a00656d2c17b8b09a51a1ac9c262654898a))

## [1.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.3.0) - 2026-10-08

### Features

- **ui:** Add pptx-ui-ribbon-actions for the powerpoint tab row ([ce94a31](https://github.com/ChristopherVR/ooxml/commit/ce94a3170ec8f09ecd83e8bf4fe424dff3225153))

### Bug Fixes

- **ui:** Keep thin pptx strokes at least one device pixel on screen ([bb1df44](https://github.com/ChristopherVR/ooxml/commit/bb1df4463b9321ce6b57214037ac938bb1d33296))
- **pptx:** Default an absent c:gapWidth to 150 ([e16f565](https://github.com/ChristopherVR/ooxml/commit/e16f5651541cfbba9b7a1280e58463c041e507d9))
- **pptx:** Clip stacked lines and areas to the plot area ([5556f31](https://github.com/ChristopherVR/ooxml/commit/5556f315cff31eb8d2be7063eb2db46ecff34d05))
- **pptx:** Label only the visible part of clipped stacked bars ([2285eef](https://github.com/ChristopherVR/ooxml/commit/2285eef11fb513364ee0994a495c41e43f33d678))
- **xlsx:** Format selection statistics with the cell number format ([649f556](https://github.com/ChristopherVR/ooxml/commit/649f5568b348083aa548b2e819da02435d68d64a))
- **docx:** Place editing mode, comments and share like office ([9fed33b](https://github.com/ChristopherVR/ooxml/commit/9fed33bda8aae213ce439510a328293d0451ce48))
- **ui:** Size the chat composer's touch layout from tokens ([42bb661](https://github.com/ChristopherVR/ooxml/commit/42bb66145246c14a93e2ade14092b78c6e2a9d09))

### Performance

- **ui:** Build the excel formula graph in idle time ([f4e3b4e](https://github.com/ChristopherVR/ooxml/commit/f4e3b4e4ce3d6d7b8221320a8165622fd4d89719))

### Refactor

- **ui:** Share the ribbon actions between excel and word ([b34bbaf](https://github.com/ChristopherVR/ooxml/commit/b34bbaf3aba00c208df249bc263a451396357d77))

## [1.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.2.0) - 2026-10-08

### Features

- **ui:** Give the visio viewer the shared theme tokens ([1121dfe](https://github.com/ChristopherVR/ooxml/commit/1121dfeea611fcf86c15b1365c7ad0beb84d51b0))
- **ui:** Extend the shared ruler for word documents ([81451bd](https://github.com/ChristopherVR/ooxml/commit/81451bd3b77b52e71d3d274f62f1887b968d2052))
- **ui:** Draw sparklines in the excel grid ([e015d99](https://github.com/ChristopherVR/ooxml/commit/e015d9963dd4429b46979873394e97022ba7d38d))
- **ui:** Extend the shared title bar and status bar tokens ([9ff07df](https://github.com/ChristopherVR/ooxml/commit/9ff07df93a6e6507cd132dafe7361a68589aec9f))
- **ui:** Add the shared comments pane ([ec3d140](https://github.com/ChristopherVR/ooxml/commit/ec3d1409316c3f3bd76c3b6fa4f4bbc4b1d22a04))
- **ui:** Share excel workbooks over the collab session ([0d274d2](https://github.com/ChristopherVR/ooxml/commit/0d274d2455cef4ef7c3f0c44578bd96a7719fbda))
- **docx:** Draw charts in the editor and print layout ([da2ed18](https://github.com/ChristopherVR/ooxml/commit/da2ed1850715cf85d01ecc4f3967aa48d9414348))
- **ui:** Add showCompatibilityToasts root option ([992adda](https://github.com/ChristopherVR/ooxml/commit/992adda597325f8d2c9ca5fcbf612ac4da1b65c0))
- **ui:** Integrate suite storage and teams host controls ([f0c9f6c](https://github.com/ChristopherVR/ooxml/commit/f0c9f6cabc3f7cbde6f8e080946375b2733856a6))
- **ui:** Add a right-aligned actions slot to the ribbon tabs ([b8943a6](https://github.com/ChristopherVR/ooxml/commit/b8943a6b49a0fa3f9f8e90debc6b8b0eb132ea8e))
- **ui:** Add a summary slot to the status bar ([c11c2b8](https://github.com/ChristopherVR/ooxml/commit/c11c2b814230a9442d970d3364a30519f6fc8ed1))

### Bug Fixes

- **ui:** Use spacing tokens in the ruler marker styles ([6acef4b](https://github.com/ChristopherVR/ooxml/commit/6acef4b098fcf47c10d8a380648caa95de1465ad))
- **xlsx:** Report sparklines as shown in the feature notes ([1db5daa](https://github.com/ChristopherVR/ooxml/commit/1db5daacd00458cdd74e6913ea5b6c627bbe6543))
- **ui:** Map chart style numbers to the palettes office uses ([c16145d](https://github.com/ChristopherVR/ooxml/commit/c16145de0c649e401259f25a0cacc06a3f5c409d))
- **ui:** Register office-ui-ruler when word creates its ruler ([e4eb8df](https://github.com/ChristopherVR/ooxml/commit/e4eb8dffbc27a863ad17da03a22572c6ffe8cd9b))
- **ui:** Publish shared visio drawings from settled state ([cb7c587](https://github.com/ChristopherVR/ooxml/commit/cb7c587e11a9d52bb86e405501f6623d2fa9eb57))
- **pptx:** Build chart style palettes over the deck theme ([7ab9527](https://github.com/ChristopherVR/ooxml/commit/7ab9527743dbb1dc1438d2d3e6e73553b13e54b7))
- **pptx:** Lay out table cell paragraphs with their own spacing ([c3db7c5](https://github.com/ChristopherVR/ooxml/commit/c3db7c57596d8f31e24b2d556ed1eea8dddad90a))
- **pptx:** Align every paragraph when a table cell is aligned ([1bb7e7d](https://github.com/ChristopherVR/ooxml/commit/1bb7e7de568a0d8a6808862fd6dc4367782e9686))
- **pptx:** Skip chart axis lines and gridlines set to no line ([c6a9fcb](https://github.com/ChristopherVR/ooxml/commit/c6a9fcb0fb07498acf6db64d9ee9417339a6f2ac))
- **pptx:** Draw value gridlines only for axes with c:majorGridlines ([3229b2e](https://github.com/ChristopherVR/ooxml/commit/3229b2e67395d24faeb803e6447fe34b07e44770))
- **pptx:** Apply a table cell run's character spacing ([6d1ee14](https://github.com/ChristopherVR/ooxml/commit/6d1ee148cbd0ea058ae032a7a3b8fe9cdace1ce1))
- **pptx:** Size stacked bars from c:gapWidth ([c951292](https://github.com/ChristopherVR/ooxml/commit/c951292dd2f4ef06b216d075554a0c5f5d6b043f))
- **pptx:** Honour c:min and c:max on stacked charts ([0895267](https://github.com/ChristopherVR/ooxml/commit/08952672d90597d8cb99102652657c6c419f5fb7))
- **xlsx:** Place editing mode, comments and share like excel ([2d161c7](https://github.com/ChristopherVR/ooxml/commit/2d161c71022b08c44d7dd7f5274acbf44f80bc1c))
- **xlsx:** Show the selection statistics before the view buttons ([c64c804](https://github.com/ChristopherVR/ooxml/commit/c64c80415c93f95db8ef48a4b4bd57f0bb0bd934))
- **ui:** List the ribbon actions and status summary slots ([65fb8af](https://github.com/ChristopherVR/ooxml/commit/65fb8afd31cd7db0bb22a4d73e90aa31b8b9c833))
- **ui:** Escape deck text in the foreignObject export document ([60ad105](https://github.com/ChristopherVR/ooxml/commit/60ad105c4753f4a9e31c24873d0da83291b037f8))

### Refactor

- **ui:** Use the Drawing type names ([02a8884](https://github.com/ChristopherVR/ooxml/commit/02a8884b2c07e8b935425fd772b9edea6c31f840))
- **ui:** Feed the xlsx office tokens from the shared bridge ([a851f3e](https://github.com/ChristopherVR/ooxml/commit/a851f3e02c6e3fc53c886aa03fdef5e62b0aca0d))
- **ui:** Drive the word ruler through office-ui-ruler ([767c09d](https://github.com/ChristopherVR/ooxml/commit/767c09dce172f384313f215bfec9ad46a4ca33f2))
- **ui:** Theme the pptx title and status bars through host tokens ([e2effd1](https://github.com/ChristopherVR/ooxml/commit/e2effd14164fa04a1476cf9f16439b5f12518528))
- **ui:** Show word comments in the shared pane ([951b4ed](https://github.com/ChristopherVR/ooxml/commit/951b4ed01e1d3f17725d15e45d960a579e7e89d1))
- **ui:** Show excel comments in the shared pane ([4a7ee1b](https://github.com/ChristopherVR/ooxml/commit/4a7ee1b40f88fd25cacb04b2ef0a6dbbc0b58138))

### Testing

- **ui:** Speed up the yjs inline comments suite ([7c8e88d](https://github.com/ChristopherVR/ooxml/commit/7c8e88d936e6539ae1e4cf12f402584bd076fcdb))
- **xlsx:** Assert one status bar and excel's tab-row actions ([91b6054](https://github.com/ChristopherVR/ooxml/commit/91b6054b0c03c637af972e9a174e5e7308f21cfb))

### Chores

- **ui:** Extend the base tsconfig in the pptx project ([581528e](https://github.com/ChristopherVR/ooxml/commit/581528e1eec8d7b8c45d79139809ba7a723939a0))
- **ui:** Regenerate the custom elements manifest for the ruler ([3a744b9](https://github.com/ChristopherVR/ooxml/commit/3a744b9fca030c32282dc1d0c9a5be39dd24dffd))
- **scripts:** Expand every wildcard in package smoke subpaths ([f240a06](https://github.com/ChristopherVR/ooxml/commit/f240a06302ce04102f52a4df11dae529009dbc3b))

## [1.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.1.0) - 2026-10-08

### Features

- **ui:** Enable proven visio group rotation interactions ([be9ca55](https://github.com/ChristopherVR/ooxml/commit/be9ca5586434432f1673d42f5a0a6560ace25d83))
- **docx:** Track plain paragraph splits and joins ([0b11ba1](https://github.com/ChristopherVR/ooxml/commit/0b11ba1e3599cd082d68862010c4c2576a5b8410))

### Bug Fixes

- **docx:** Retain locked caches during field updates ([9cad7c9](https://github.com/ChristopherVR/ooxml/commit/9cad7c9b61fd76d900cef945f6766547e164e64e))
- **docx:** Repair complex field lock metadata after edits ([93b8b4e](https://github.com/ChristopherVR/ooxml/commit/93b8b4e9662c5aaf0bb7a94f599492d0441ffa93))

### Testing

- **docx:** Verify mounted tracked field replacements ([c305e45](https://github.com/ChristopherVR/ooxml/commit/c305e459da59d489e241b164cf049956e7c2c52f))

## [1.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@1.0.0) - 2026-10-07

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
- **xlsx:** Pair gradient fields with shared range controls ([dba0182](https://github.com/ChristopherVR/ooxml/commit/dba01824576dc7d329e0e4185ecf8a302f75e823))
- **docx:** Resolve inline object formatting history ([9689395](https://github.com/ChristopherVR/ooxml/commit/9689395a265d78a0f472f4880b6191130d2a9b43))
- **docx:** Project prior inline object formatting ([73691b8](https://github.com/ChristopherVR/ooxml/commit/73691b88ba16cf53b10aaaf68696ecb1c95980e8))
- **docx:** Record inline object formatting in shared history ([5de353d](https://github.com/ChristopherVR/ooxml/commit/5de353df2cf0b61b921dd2fef0141485292db1d8))
- **xlsx:** Add native named gradient preset gallery ([47ec692](https://github.com/ChristopherVR/ooxml/commit/47ec69208803df71d035ba191653134ec475ff26))
- **docx:** Preserve hard-break formatting and shared history ([a4dfbc4](https://github.com/ChristopherVR/ooxml/commit/a4dfbc40088ad577195695092149bdd195d798f2))
- **visio:** Resize native local lines through the width cell ([cdb9b5f](https://github.com/ChristopherVR/ooxml/commit/cdb9b5f5e2f393de2e740489920e70bdc820f1c2))
- **docx:** Share font commands across text and inline objects ([469c0d4](https://github.com/ChristopherVR/ooxml/commit/469c0d4b8f9d3a43dbcb2ef907ce472c2ba8e5ad))
- **xlsx:** Add rectangular gradient geometry controls ([e10c21a](https://github.com/ChristopherVR/ooxml/commit/e10c21a08bf6fdc3238504d7434db3f0b2a8b68f))
- **visio:** Drag local line endpoints on the canvas ([f68d353](https://github.com/ChristopherVR/ooxml/commit/f68d35354731f13c283032d81d2d11aec9c4b783))
- **docx:** Preserve inline hyperlinks through shared commands ([d1e7bf0](https://github.com/ChristopherVR/ooxml/commit/d1e7bf05f53d7b84fa2b7da3aec4ea006f629b8f))
- **xlsx:** Author radial and path fills on chart series ([2d3652a](https://github.com/ChristopherVR/ooxml/commit/2d3652ad10b2422302dbe457bb6899f2e56cb7bb))
- **visio:** Create straight lines through shared drawing tools ([f67c10f](https://github.com/ChristopherVR/ooxml/commit/f67c10f3032f03e4c4b5b01f1caafe0395bb7af6))
- **docx:** Share independent inline comment anchors ([4397b4b](https://github.com/ChristopherVR/ooxml/commit/4397b4bf5629a7a9da21a34b286f01d2b0853136))
- **ui:** Embed teams settings in the workspace ([6b13bae](https://github.com/ChristopherVR/ooxml/commit/6b13bae9b7fbb62a320d088a66eacc52f00a9c44))
- **ui:** Refine shared files commands and sorting ([9372d61](https://github.com/ChristopherVR/ooxml/commit/9372d61fecf826888d184a48d3f3f1c063328174))
- **xlsx:** Format chart and plot background fills ([9237f7f](https://github.com/ChristopherVR/ooxml/commit/9237f7f2ec5851088a28d2af5ca82d02806f5438))
- **visio:** Create and resize native ellipses with shared logic ([6c4d008](https://github.com/ChristopherVR/ooxml/commit/6c4d00839469577dfff31a61e27150c7bd281c53))
- **xlsx:** Format and paint chart title and legend fills ([4255dcd](https://github.com/ChristopherVR/ooxml/commit/4255dcdee2fbf4c62ea9260ffcf3a9856ebb859b))
- **visio:** Rotate local shapes through shared editing ([c68e4f4](https://github.com/ChristopherVR/ooxml/commit/c68e4f471d9fdd2927bdb47a13c95b78c0bd706e))
- **visio:** Rotate shapes with shared pointer geometry ([407fa61](https://github.com/ChristopherVR/ooxml/commit/407fa614c7f919052d44d9e31f7abfbcfe6df50d))
- **visio:** Render live rotation previews through shared svg ([87c3957](https://github.com/ChristopherVR/ooxml/commit/87c3957b5967466db44cbc95b08f5cfff21d81a7))
- **visio:** Share native quarter-turn command preparation ([c342e79](https://github.com/ChristopherVR/ooxml/commit/c342e79b82930797a7bf3a16b89a3bbe86d0128e))
- **visio:** Add shared nested quarter-turn menus ([b1c7377](https://github.com/ChristopherVR/ooxml/commit/b1c737749e22e4340ea04ddd695ada3b5049dc33))
- **visio:** Flip local shapes through shared geometry edits ([cffd415](https://github.com/ChristopherVR/ooxml/commit/cffd415a9fd7a8866f3f07dae027850dccb17c82))
- **xlsx:** Wrap chart titles with shared text flow ([14a33ed](https://github.com/ChristopherVR/ooxml/commit/14a33ed2ee58f8469e5d24a0a36923a3922f23c4))

### Bug Fixes

- **docx:** Distinguish footnotes and endnotes with shared ids ([874ff3b](https://github.com/ChristopherVR/ooxml/commit/874ff3b325a0da5675c34786f14f68cc4e31bc1d))
- **visio:** Project oblique stroke gradients in physical bounds ([2a05f37](https://github.com/ChristopherVR/ooxml/commit/2a05f37fb9e7e2e7683d0566a2831cc0122360cf))
- **visio:** Project saved oblique fills through physical bounds ([938ceae](https://github.com/ChristopherVR/ooxml/commit/938ceae0aaa1a7db365f577f36550863757f3f8f))
- **chart:** Paint native rectangular path gradients ([af81015](https://github.com/ChristopherVR/ooxml/commit/af81015bca6823dc505c26c006b2a99eb2e85c8f))
- **docx:** Locate imported inline comment anchors ([7ecbe15](https://github.com/ChristopherVR/ooxml/commit/7ecbe15f2e9b25401316579ad35e855b5add6b90))
- **visio:** Preserve drawn line endpoints beyond paper edges ([6cc3708](https://github.com/ChristopherVR/ooxml/commit/6cc37087579742326cacec4b8b670b869c1ad48f))
- **docx:** Anchor comments to complete complex fields ([065cb5c](https://github.com/ChristopherVR/ooxml/commit/065cb5c1c8554e9cdbe7b61a807d9efff1ffc2de))
- **docx:** Undo comment records with their anchors ([c736fab](https://github.com/ChristopherVR/ooxml/commit/c736fabf6d76c7e5cf87f137745e7dc1ea21bdba))
- **docx:** Retain body edits during yjs settings updates ([62d3fbd](https://github.com/ChristopherVR/ooxml/commit/62d3fbd3a5b852cb78619f3006ec982e5bbc4230))
- **docx:** Retain complete simple field comment scopes ([30500ef](https://github.com/ChristopherVR/ooxml/commit/30500efc737d69b920530893bf4de24b629b1dd9))
- **visio:** Preserve drawn boxes beyond scaled paper edges ([0048416](https://github.com/ChristopherVR/ooxml/commit/0048416f0cca19f7d3888e4c71c1d1d09583792e))
- **docx:** Retain adjacent simple field boundaries ([9303f68](https://github.com/ChristopherVR/ooxml/commit/9303f68aab372012d833669aa4eb45ceffba7726))
- **docx:** Copy field results as formatted literal text ([797db1b](https://github.com/ChristopherVR/ooxml/commit/797db1ba8f8942b2b364833e6a065504486ceaac))
- **docx:** Retain simple fields during result replacements ([908c45e](https://github.com/ChristopherVR/ooxml/commit/908c45ea9da8bf6ca75b7a4faefab87db44711d4))
- **docx:** Preserve empty fields through deletion and review ([e3c06a7](https://github.com/ChristopherVR/ooxml/commit/e3c06a73632b21645ff6553ed85d5426bfe49e53))
- **docx:** Share field-aware deletion across clipboard paths ([408ecb8](https://github.com/ChristopherVR/ooxml/commit/408ecb8a12549b953777c3037074280110ddd017))
- **xlsx:** Measure chart title and legend text in the browser ([e74cf9e](https://github.com/ChristopherVR/ooxml/commit/e74cf9e85fec51ee29fee5c2ad9f892c38a1c12f))
- **xlsx:** Align chart title lines with measured font boxes ([8499a58](https://github.com/ChristopherVR/ooxml/commit/8499a584ea11a03cb25517f3d6dad3b16104b375))
- **ui:** Preserve feedback and history for blocked visio flips ([9feb751](https://github.com/ChristopherVR/ooxml/commit/9feb75113d0e0d3f01bf509bbe55d08ee46af7ce))
- **docx:** Remove incomplete field structure from clipboard ([1539bbc](https://github.com/ChristopherVR/ooxml/commit/1539bbc9a136a904aad1e3b73f59834ac195ccd8))
- **ui:** Avoid viewport scans when clearing visio handles ([091cc4f](https://github.com/ChristopherVR/ooxml/commit/091cc4f36a833e66d59a3465d75eac1623650427))
- **ui:** Refresh the published custom element manifest ([ac3acb6](https://github.com/ChristopherVR/ooxml/commit/ac3acb6ad7af6bbbfba5536b119367ecff1e78a1))
- **pptx:** Project rectangular chart gradients in every binding ([8bc5ee3](https://github.com/ChristopherVR/ooxml/commit/8bc5ee3be9584e37a251ae72701ed9d2d392448f))
- **ci:** Clear lint errors in chart and drawing checks ([f331e67](https://github.com/ChristopherVR/ooxml/commit/f331e670ca9c52a76e048648e55d0660d925f7c4))

## [0.31.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.31.0) - 2026-10-07

### Features

- **teams:** Add embedded content previews ([c127224](https://github.com/ChristopherVR/ooxml/commit/c127224861720dd2d37e24390f940e642588b559))
- **xlsx:** Repeat copied blocks across selected paste ranges ([ac0ce3d](https://github.com/ChristopherVR/ooxml/commit/ac0ce3dd50810162fb71b285ecd1cf3e90f3138a))
- **ui:** Share the PowerPoint colour picker palette ([1c4e1a1](https://github.com/ChristopherVR/ooxml/commit/1c4e1a10f235b4d9949e598922e18fc68a757258))
- **teams:** Add shared tabs and workbook save copies ([35d637a](https://github.com/ChristopherVR/ooxml/commit/35d637acf7cebeb1453d02bd4ac792690b5ae2c0))
- **visio:** Render native-sized open arrowheads ([aca53b5](https://github.com/ChristopherVR/ooxml/commit/aca53b5ab43e771b39ed3d4f2b07adc6163a1c7f))
- **visio:** Render native curved open arrowheads ([4576cf7](https://github.com/ChristopherVR/ooxml/commit/4576cf75cef7b031ae3b44b82b0ffc85ed8a7272))
- **xlsx:** Support combined paste special options ([725d97e](https://github.com/ChristopherVR/ooxml/commit/725d97e0dd0e3759813dead0a2cd12ee0f99ee35))
- **teams:** Create and upload channel workbooks ([caa8442](https://github.com/ChristopherVR/ooxml/commit/caa8442b4f76171c9a763999e44e58dec545ebe8))
- **visio:** Match native filled arrows on straight connectors ([e4a4c57](https://github.com/ChristopherVR/ooxml/commit/e4a4c57973c025cb79764d4cb41fac152c69bc8e))
- **xlsx:** Implement native paste arithmetic operations ([bc9f9ef](https://github.com/ChristopherVR/ooxml/commit/bc9f9efa06b439fd1a216d5de9040f0c19aae24d))
- **xlsx:** Support all except borders paste ([025bf20](https://github.com/ChristopherVR/ooxml/commit/025bf20f7f85140186c766006a4db25880828fda))
- **teams:** Preview powerpoint slides inside channels ([0be35e7](https://github.com/ChristopherVR/ooxml/commit/0be35e7b096190a46ab0d9323a6d3bb9b6862e04))
- **xlsx:** Implement column widths paste ([03cfd50](https://github.com/ChristopherVR/ooxml/commit/03cfd5047fcbcf8500e0662b6bab3b432b1f5d03))
- **pptx:** Migrate shared renderer and editing into core and ui ([ba4cd0d](https://github.com/ChristopherVR/ooxml/commit/ba4cd0dc64707ed32d4386c14b80b0ad8a50300a))
- **teams:** Download local workbook copies ([62211da](https://github.com/ChristopherVR/ooxml/commit/62211da7aa37784a744d4390878b5f16d0a19112))
- **xlsx:** Paste notes and validation rules ([eb51374](https://github.com/ChristopherVR/ooxml/commit/eb51374e6d7ed77a057bcc3274d7ef0bd6b936ee))
- **teams:** Cancel file transfers and report batch progress ([9147775](https://github.com/ChristopherVR/ooxml/commit/9147775d34bc2018fd56d7c039c8762c6fa5bf7f))
- **visio:** Insert source-backed pages with native reopen checks ([d6ccef6](https://github.com/ChristopherVR/ooxml/commit/d6ccef697508fe11e8ef79bc12e1f70f8a211bd1))
- **teams:** Cancel workbook copy saves without losing edits ([f991f12](https://github.com/ChristopherVR/ooxml/commit/f991f1234cace2026d037c1203e20e10712c05ac))
- **docx:** Add shared Yjs editor collaboration ([af0ec8e](https://github.com/ChristopherVR/ooxml/commit/af0ec8e5a7d47a31433f1c33943de9ae51144b61))
- **visio:** Reorder pages with stable selection and history ([935f3cb](https://github.com/ChristopherVR/ooxml/commit/935f3cbe213c83f6ae44730dc7ff01119dfdf561))
- **docx:** Flow continuous sections on a shared page ([1909ef3](https://github.com/ChristopherVR/ooxml/commit/1909ef3b5e4935bd8ff9bbba63b83b191efff92f))
- **teams:** Render markdown tables and task lists ([d3e9827](https://github.com/ChristopherVR/ooxml/commit/d3e9827b562cb7c5824361080468484ce20b1bf4))
- **xlsx:** Preserve conditional formats through clipboard operations ([91a856a](https://github.com/ChristopherVR/ooxml/commit/91a856ae3137b960472d0df713ddb95258c85af7))
- **teams:** Add focused channel thread conversations ([e260cca](https://github.com/ChristopherVR/ooxml/commit/e260ccac17474e7325546f71f06fab74e9474e80))
- **visio:** Rename pages with references and shared dialog ([a3154d0](https://github.com/ChristopherVR/ooxml/commit/a3154d0045a39c89c9d8f77020fb06ba0e393956))
- **teams:** Add personal followed thread navigation ([e19b0c1](https://github.com/ChristopherVR/ooxml/commit/e19b0c1d466c661d28c0d59fdb5dfbe50d95fc92))
- **teams:** Track unread followed thread activity ([711fed5](https://github.com/ChristopherVR/ooxml/commit/711fed5ba0e4fb5b29112e3aa65243a3d03eca11))
- **teams:** Automatically follow authored threads ([80b1f85](https://github.com/ChristopherVR/ooxml/commit/80b1f85459a9d5b653ac587702235adef02eed86))
- **xlsx:** Render linked data-bar appearance settings ([859552f](https://github.com/ChristopherVR/ooxml/commit/859552fb68dc3be9a2f84fde914f17f8c72a7078))
- **visio:** Delete pages with native cache and background handling ([e536c35](https://github.com/ChristopherVR/ooxml/commit/e536c3553ad87ccc4e35a1d2212ab65bb22e821f))
- **docx:** Synchronize comment threads through Yjs ([817c1cc](https://github.com/ChristopherVR/ooxml/commit/817c1ccbe3116aedb41cd4b41013ed8fff3064a2))
- **pptx:** Move snapshots and cached drawing bounds into core ([f13d837](https://github.com/ChristopherVR/ooxml/commit/f13d83743ce937b5b8c5c66d0abc130d78da8dbb))
- **teams:** Preserve personal message drafts across views ([3287056](https://github.com/ChristopherVR/ooxml/commit/328705692aad1cd99a9427a0823564d703e33011))
- **xlsx:** Calculate data-bar axes and signed lengths ([42cc6e7](https://github.com/ChristopherVR/ooxml/commit/42cc6e777d77c55318105d7cf51f6b730e855e43))
- **teams:** Recover and cancel chat attachment transfers ([36332c2](https://github.com/ChristopherVR/ooxml/commit/36332c23480f95d87a093d3cde906ff405ff8019))
- **docx:** Synchronize track changes recording ([2e49393](https://github.com/ChristopherVR/ooxml/commit/2e493931f821785829127c69cd133b9b360db680))
- **visio:** Apply native layer colors and classic linear fills ([72743c2](https://github.com/ChristopherVR/ooxml/commit/72743c20f450be8c3b9c3ed9fe2741dd554a3f89))
- **docx:** Share revision recording and resolution ([26c54cd](https://github.com/ChristopherVR/ooxml/commit/26c54cd5db2c8ed69547540ed4448c979357cde4))
- **teams:** Align shared files commands and list layout ([011bf5b](https://github.com/ChristopherVR/ooxml/commit/011bf5bec452e7746e7dd4dbb0db86d9bd31f754))
- **xlsx:** Reuse shared chart gallery and edit grouping ([9dc95e9](https://github.com/ChristopherVR/ooxml/commit/9dc95e9f5797ba62f0ce0cf929dbd88a941ad2ac))
- **teams:** Organize settings and save personal appearance ([c31c15c](https://github.com/ChristopherVR/ooxml/commit/c31c15c8e7e7ef99b99ef8757dcafd491316aef2))
- **ui:** Resolve smartart theme fonts and drawing colors ([9daa589](https://github.com/ChristopherVR/ooxml/commit/9daa589d8dddba52c810efead7d7314886b580fb))
- **visio:** Render native hatch fill tiles ([1bf7486](https://github.com/ChristopherVR/ooxml/commit/1bf7486161cb286f15ec0775bae7aa1cad1124d8))
- **docx:** Restore prior run properties on revision rejection ([9427440](https://github.com/ChristopherVR/ooxml/commit/94274409912976a358179ee79a16e3c5da9f88dc))
- **chart:** Share Office chart color palettes ([bd436dd](https://github.com/ChristopherVR/ooxml/commit/bd436dd9dc392805f84a2c483c67f09e424b2e5d))
- **teams:** Add file actions and browser viewer preferences ([781872c](https://github.com/ChristopherVR/ooxml/commit/781872cab23d53a2bf11add022710d37b13c3dea))
- **docx:** Resolve imported formatting in shared review commands ([5ced959](https://github.com/ChristopherVR/ooxml/commit/5ced9591c6687df7e4c1d9773eedd855212bb328))
- **teams:** Save chat density and flush posts before navigation ([fb4284a](https://github.com/ChristopherVR/ooxml/commit/fb4284a237f54ea03c498bbff2854742122cceb5))
- **docx:** Restore prior paragraph formatting on rejection ([4612ec0](https://github.com/ChristopherVR/ooxml/commit/4612ec06e7a5e5fa70cefb51e285a8113da5e5a0))
- **teams:** Align shell menus and profile status controls ([613e54e](https://github.com/ChristopherVR/ooxml/commit/613e54e3c06e6e36c1c652acfd02c4d64756f686))
- **docx:** Resolve paragraph formatting in shared review commands ([0221310](https://github.com/ChristopherVR/ooxml/commit/02213106c5aa9d17fb48c2b247032b15b2ccaf1d))
- **visio:** Preserve page hatch orientation and tile phase ([8b13665](https://github.com/ChristopherVR/ooxml/commit/8b13665ad715f703a983938b47c6b82ba87a6aee))
- **xlsx:** Add shared Change Colors gallery and native palette edits ([c0e42f0](https://github.com/ChristopherVR/ooxml/commit/c0e42f0b611371ffef7334fa950db5ce9a98cbdd))
- **docx:** Preserve script-specific fonts through tracked edits ([a698c3a](https://github.com/ChristopherVR/ooxml/commit/a698c3a85e60d6c0bf554ec2eb10d16096caee98))
- **visio:** Render native classic radial fills ([e26a6f5](https://github.com/ChristopherVR/ooxml/commit/e26a6f5e7464f3f37b940e36137e13531be55c7b))
- **teams:** Configure shared files through an add-tab dialog ([b39ada7](https://github.com/ChristopherVR/ooxml/commit/b39ada754ac19e542c710f3e785d188cdec4b570))
- **docx:** Preserve overlapping text and formatting revisions ([88582ed](https://github.com/ChristopherVR/ooxml/commit/88582ed132cd20ef1620f1b3c59904e8650eb34c))
- **visio:** Render native classic region gradients ([92b9251](https://github.com/ChristopherVR/ooxml/commit/92b92518ac72d67630cc961882a0eb64349f4aa5))
- **teams:** Search settings and save app label preferences ([3270b52](https://github.com/ChristopherVR/ooxml/commit/3270b52ab84058a6d2e0840087eb3501038be64c))
- **docx:** Retain opaque run properties through tracked text splits ([52d5e2a](https://github.com/ChristopherVR/ooxml/commit/52d5e2a80770f4e6de7f567ab15d7a7890c719bf))
- **visio:** Render saved oblique gradients in bounding boxes ([7194727](https://github.com/ChristopherVR/ooxml/commit/71947272d8d617a2c6ee21c6e76cda9861492c91))
- **xlsx:** Render imported native chart appearance ([c14f42d](https://github.com/ChristopherVR/ooxml/commit/c14f42d99db1aad93ff522a4436aab29606d52d6))
- **docx:** Record run formatting in shared track changes ([6536756](https://github.com/ChristopherVR/ooxml/commit/653675636cfab8f927f76f9fb242d83f9eba5558))
- **docx:** Honor formatting and move recording preferences ([98cb8e3](https://github.com/ChristopherVR/ooxml/commit/98cb8e365a792352a2123a52d57ad6fc5bdcfb1a))
- **teams:** Connect shared tabs to channel conversations ([9797022](https://github.com/ChristopherVR/ooxml/commit/9797022a4fb908b6ef1df57e29901eb53d9cc5ac))
- **teams:** Refine settings switches and panel scrolling ([0e10bc5](https://github.com/ChristopherVR/ooxml/commit/0e10bc55af35b1e206d957b31838f18bcd397938))
- **docx:** Retain paragraph property bases through review edits ([af2b24c](https://github.com/ChristopherVR/ooxml/commit/af2b24cfca36df8da11de71d9b6a62f0a76ba0de))
- **teams:** Restore compact channel navigation ([861c203](https://github.com/ChristopherVR/ooxml/commit/861c203a897f3f72917918a89a2b4eef8b135845))
- **docx:** Record paragraph formatting in shared track changes ([bddb5f9](https://github.com/ChristopherVR/ooxml/commit/bddb5f9f91a9555121b5a3361721caabf10cf800))
- **xlsx:** Render imported native chart shadows ([ab83de0](https://github.com/ChristopherVR/ooxml/commit/ab83de0bc39002955cf915922d4b027f13da760e))
- **docx:** Expose shared review recording preferences in a dialog ([ea73e60](https://github.com/ChristopherVR/ooxml/commit/ea73e603f0f791c183101c2b7be8e4347c066f1a))
- **teams:** Create channels through an in-app dialog ([65bc42f](https://github.com/ChristopherVR/ooxml/commit/65bc42fc7d5214784222e20db655c8cf872f1c39))
- **xlsx:** Honor native chart gap width and overlap ([42b7d63](https://github.com/ChristopherVR/ooxml/commit/42b7d63d9bd025ca0113b6f84c9f22ea37a986ab))
- **docx:** Project prior paragraph formatting in original review ([c7260b8](https://github.com/ChristopherVR/ooxml/commit/c7260b8d5330a7e1a8e0e851674b44bce5ce85bd))
- **xlsx:** Add docked chart series spacing controls ([19ef348](https://github.com/ChristopherVR/ooxml/commit/19ef348e76d5046170edd9e50bb496dbd094207f))
- **docx:** Project prior formatting in original print layout ([582b4da](https://github.com/ChristopherVR/ooxml/commit/582b4da5fdeadcbe1d50845e20055905be6edd56))
- **xlsx:** Reuse shared range controls for chart spacing ([6d3140b](https://github.com/ChristopherVR/ooxml/commit/6d3140bdcac9578361a127c5f93e1d7185638bb5))
- **docx:** Honor review text visibility in paginated layout ([7b3fe73](https://github.com/ChristopherVR/ooxml/commit/7b3fe735269caa92795129b66caa8aa748f32c65))
- **xlsx:** Edit individual chart series fills ([94c1f0f](https://github.com/ChristopherVR/ooxml/commit/94c1f0f820d6c01b055f5c37b4c63a740fa56ea1))
- **docx:** Render prior run formatting in original review ([89c698f](https://github.com/ChristopherVR/ooxml/commit/89c698f815cbe480fa437c744d0319686ce5b1e0))
- **teams:** Render PowerPoint files with the shared DOM viewer ([eff1672](https://github.com/ChristopherVR/ooxml/commit/eff167219c4ef50759f07e02f0b920095785b693))
- **xlsx:** Add solid chart fill transparency controls ([60f5c51](https://github.com/ChristopherVR/ooxml/commit/60f5c51fcc46e8edd48d0a25c9189113d7e799b1))
- **visio:** Render saved path fills with shared gradient paints ([e0b7ee9](https://github.com/ChristopherVR/ooxml/commit/e0b7ee9953329306029d2d584562267fdd59222e))
- **docx:** Project review formatting in story editing views ([8d4c40c](https://github.com/ChristopherVR/ooxml/commit/8d4c40cc4552a1a6713037d6ca79b35c428138f5))
- **teams:** Refine settings navigation and appearance previews ([e2cd399](https://github.com/ChristopherVR/ooxml/commit/e2cd3992b7406d06ab4fa0adc20aa5d0d202a68f))

### Bug Fixes

- **xlsx:** Preserve copied blanks and repeat directional fills ([6fc8f8d](https://github.com/ChristopherVR/ooxml/commit/6fc8f8df2275936c3c62ee6ea8317a9b463e5848))
- **xlsx:** Copy cells in every ribbon fill direction ([02adfb6](https://github.com/ChristopherVR/ooxml/commit/02adfb64a83f9149c5283dc81ca3d0c75ce0386f))
- **visio:** Match native short end-arrow stems ([3219c3f](https://github.com/ChristopherVR/ooxml/commit/3219c3fb03b21c4d1645d0e02887c8d6c7e0812b))
- **visio:** Normalize drawing scales to physical page inches ([0c320b5](https://github.com/ChristopherVR/ooxml/commit/0c320b50d6edda5ce6d9a7ccba4e1c300a06833b))
- **docx:** Retain page field restarts across continuous sections ([04cce34](https://github.com/ChristopherVR/ooxml/commit/04cce34d7d6ce56deffffb05f124169e207344bb))
- **docx:** Retain concurrent overlapping comment anchors ([b131720](https://github.com/ChristopherVR/ooxml/commit/b131720f41a19dc4f4ba1145a857bd8e428b48f6))
- **ui:** Refresh Teams thread custom element manifest ([eddc15b](https://github.com/ChristopherVR/ooxml/commit/eddc15bc9ccfc281efd3e31abeb51be7936a662d))
- **docx:** Export linked moves that native word can open ([3fda2d2](https://github.com/ChristopherVR/ooxml/commit/3fda2d2d9fe2af970aff28c76fdb96089db637a2))
- **docx:** Timestamp recorded text revisions ([d657580](https://github.com/ChristopherVR/ooxml/commit/d6575805a22a7e02172aab674299e2e43953474a))
- **docx:** Preserve tracked run formatting through text edits ([ecfde3c](https://github.com/ChristopherVR/ooxml/commit/ecfde3c526ce16a41246f1ec26b22fe0a1921463))
- **docx:** Preserve paragraph revision snapshots through text edits ([30d586d](https://github.com/ChristopherVR/ooxml/commit/30d586d1893090538aa45dfe8bc1f42652638071))
- **pptx:** Preserve combo chart formatting and table subscripts ([7518420](https://github.com/ChristopherVR/ooxml/commit/75184207b96f061a557f675ef061c4c9a838393a))
- **pptx:** Apply PowerPoint table cell spacing and margins ([c5feb77](https://github.com/ChristopherVR/ooxml/commit/c5feb77c3a8e7daec77c2575092e946a3614e5ef))
- **pptx:** Resolve chart text fonts across runs and scripts ([6d00580](https://github.com/ChristopherVR/ooxml/commit/6d00580398c698e2cf4140ed2f709883b29f475d))
- **pptx:** Include bullet text runs in paragraph strut sizing ([b10c8cd](https://github.com/ChristopherVR/ooxml/commit/b10c8cd89ae3ed4ee87cf1a38f7892928858bac1))
- **pptx:** Wrap Korean text at word boundaries ([cfa6b1d](https://github.com/ChristopherVR/ooxml/commit/cfa6b1d9d27b43685b6b5e1a6ef7cf7a63a73229))
- **teams:** Declare chat density spacing tokens ([e122287](https://github.com/ChristopherVR/ooxml/commit/e122287ef9960899b72792e38f89c37c265d3244))
- **docx:** Honor style page breaks and invalidate cached markers ([64d02c8](https://github.com/ChristopherVR/ooxml/commit/64d02c86d2205380c969fc4be3d06476901f9c65))
- **visio:** Report native gradient raster fidelity gaps ([f30a2e4](https://github.com/ChristopherVR/ooxml/commit/f30a2e42f3f3fe8f815c86cd88dc7ce028ddb0ce))
- **visio:** Reproduce native opaque gradient paint ([d6930d8](https://github.com/ChristopherVR/ooxml/commit/d6930d87fe0a3d8ddced21d66094e6d63776d042))
- **visio:** Remove transparent region fill seams ([562e07e](https://github.com/ChristopherVR/ooxml/commit/562e07e8bf41be7b23e3c27e6166c98af0a2a830))
- **docx:** Preserve and filter inline object revisions ([0125d83](https://github.com/ChristopherVR/ooxml/commit/0125d83a8fe243f663c6867d76e7ffd79390d3cc))

### Refactor

- **docx:** Share comment editing commands in core ([51ad69c](https://github.com/ChristopherVR/ooxml/commit/51ad69ccd3b61e2472bbee40fda65b3eaed43e3c))
- **visio:** Use extensionless relative source imports ([2495aa9](https://github.com/ChristopherVR/ooxml/commit/2495aa92d52a0135106695a2a39a72c9f98cf177))
- **docx:** Share mark-to-run formatting conversion ([cba7fb1](https://github.com/ChristopherVR/ooxml/commit/cba7fb1ce7733a3faf6c9e463124ae69a47f6835))
- Use extensionless relative typescript imports ([ef81f39](https://github.com/ChristopherVR/ooxml/commit/ef81f394cd2f275bcc9db87830db24b0adb2ec8b))
- **docx:** Share paragraph attribute conversion ([132ce8b](https://github.com/ChristopherVR/ooxml/commit/132ce8ba237a61bbe2dbc93a0d76f80da17b0c00))
- **pptx:** Share the DOM renderer for embedded viewers ([2e3219c](https://github.com/ChristopherVR/ooxml/commit/2e3219cff733e1f49094806119f3da78a50762ee))

## [0.30.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.30.1) - 2026-10-07

## [0.30.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.30.0) - 2026-10-06

### Features

- **ui:** Add the suite tab model and a tabbed launcher shell ([8ede628](https://github.com/ChristopherVR/ooxml/commit/8ede628c6421794f93ec281eeb7f0e163d574b14))
- **ui:** Pin and drag suite tabs, and give the top bar one brand mark ([0a30d8a](https://github.com/ChristopherVR/ooxml/commit/0a30d8a4974d53eddedd896cf01b1820cee4a223))

### Bug Fixes

- **xlsx:** Harden code-scanning findings across areas ([90ee4b3](https://github.com/ChristopherVR/ooxml/commit/90ee4b33e1253f21cd0df299af468d550f85eddc))
- **xlsx:** Use Reflect for dynamic property writes and tighten sanitizers ([b663413](https://github.com/ChristopherVR/ooxml/commit/b66341384d972d73182b06c6b4c706c0462f9364))

### Dependencies

- **deps:** Align emf-converter on 4.8.21 ([3c2859d](https://github.com/ChristopherVR/ooxml/commit/3c2859d0a43e66666015debaeaa985888727db95))

## [0.29.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.29.3) - 2026-10-06

### Refactor

- Make src/core a workspace package (by @ChristopherVR) ([d5b8d6d](https://github.com/ChristopherVR/ooxml/commit/d5b8d6d91161c9ae631aa84436afb35105ac9517))

## [0.29.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.29.2) - 2026-10-05

### Refactor

- Move ooxml-ui from packages/ui to src/ui (by @ChristopherVR) ([86901f3](https://github.com/ChristopherVR/ooxml/commit/86901f3edaf0d74363d06488bd8f5724be9f807e))
- Move the library into src/core, next to src/ui (by @ChristopherVR) ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Chores

- Merge the release commit into the restructure (by @ChristopherVR) ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## [0.29.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.29.1) - 2026-10-05

### Bug Fixes

- **ui:** Keep the popup hook on a closed gallery's placeholder (by @ChristopherVR) ([44f0060](https://github.com/ChristopherVR/ooxml/commit/44f0060aca918d9153f608e7c0d4d9fa999cbb11))
- **ui:** Repaint the select trigger when aria-label changes (by @ChristopherVR) ([50c38ff](https://github.com/ChristopherVR/ooxml/commit/50c38ff583b52991aaec9a81b3241396c714d28a))
- **ui:** Repaint the select trigger when aria-label changes (by @ChristopherVR) ([4a17d1c](https://github.com/ChristopherVR/ooxml/commit/4a17d1c2c5291f2b56057443151fba69ce072871))
- **ui:** Keep Tab inside the open File view and let F6 reach the status bar (by @ChristopherVR) ([7930c2a](https://github.com/ChristopherVR/ooxml/commit/7930c2ad2114a31652c3dc5966f56f81336e0579))

## [0.29.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.29.0) - 2026-10-05

### Features

- **ui:** Export the visio demo document from ooxml-ui/visio (by @ChristopherVR) ([0ea4098](https://github.com/ChristopherVR/ooxml/commit/0ea4098b294361f98b244788f3c833427bc3fe22))

## [0.28.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.28.0) - 2026-10-05

### Features

- **ui:** Move the xlsx editor element into ooxml-ui/xlsx (by @ChristopherVR) ([cdf0be0](https://github.com/ChristopherVR/ooxml/commit/cdf0be0f8f106deb356ddaca6a797ed0f0b1ec71))
- **ui:** Move the docx editor element into ooxml-ui/docx (by @ChristopherVR) ([680cc07](https://github.com/ChristopherVR/ooxml/commit/680cc07b085729b9d9b6e2fed65133ff275805da))
- **ui:** Move the visio viewer and the teams app into ooxml-ui (by @ChristopherVR) ([2b8605a](https://github.com/ChristopherVR/ooxml/commit/2b8605a4bcf750ecc84758091160ca9b7f490b1d))
- **xlsx:** Move the DOM-free editor logic into core (by @ChristopherVR) ([d6c6be1](https://github.com/ChristopherVR/ooxml/commit/d6c6be13ec5a1aa5826ca810a8a98b020d5c0878))
- **docx:** Move the DOM-free editor modules into core (by @ChristopherVR) ([e3bd270](https://github.com/ChristopherVR/ooxml/commit/e3bd2705501d0d30c715878ff2da87ff407fb961))
- **visio:** Move the DOM-free viewer modules into core (by @ChristopherVR) ([956cb90](https://github.com/ChristopherVR/ooxml/commit/956cb90371477a2e97e9036caf6f7b562d2a598b))

### Chores

- Lint with oxlint and pin oxfmt (by @ChristopherVR) ([e6e9aad](https://github.com/ChristopherVR/ooxml/commit/e6e9aade4bd74b3587acb80bd341b3e9505caf0b))

## [0.27.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.27.2) - 2026-10-05

## [0.27.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.27.1) - 2026-10-05

## [0.27.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.27.0) - 2026-10-05

### Features

- **ui:** Share KeyTip assignment and badges between products (by @ChristopherVR) ([5204d67](https://github.com/ChristopherVR/ooxml/commit/5204d676299c743b3aff21cceeb6ab1eb5fb0888))

## [0.26.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.26.0) - 2026-10-05

### Features

- **ui:** Publish a Custom Elements Manifest (by @ChristopherVR) ([2b00265](https://github.com/ChristopherVR/ooxml/commit/2b002654a786c6f1eb945e2ad2d19ab304d85e48))
- **ui:** Let KeyTips start and stop from code (by @ChristopherVR) ([88d8016](https://github.com/ChristopherVR/ooxml/commit/88d8016a9d7f2205471a71fb0e4465d51723f70a))
- **ui:** Tint the tab of a contextual ribbon panel (by @ChristopherVR) ([5e5d75c](https://github.com/ChristopherVR/ooxml/commit/5e5d75c115c4d626d59f046b2b3567c2345c4309))
- **ui:** Let a ribbon hide tabs by reason and expose its tab buttons (by @ChristopherVR) ([ba38042](https://github.com/ChristopherVR/ooxml/commit/ba38042dd99b26cd2c6d4f1183b3e1b5badd9789))
- **ui:** Add collapse and peek to the ribbon (by @ChristopherVR) ([4b187a0](https://github.com/ChristopherVR/ooxml/commit/4b187a06137caf760ded1c0ce86a970b2314eb50))
- **ui:** Share the ribbon overflow folding between products (by @ChristopherVR) ([c0a5aab](https://github.com/ChristopherVR/ooxml/commit/c0a5aab96b2fe533c531e3edcb4feb0ba5d9c013))

### Bug Fixes

- **ui:** Keep the manifest tooling out of the declaration build (by @ChristopherVR) ([4d2499f](https://github.com/ChristopherVR/ooxml/commit/4d2499fea7f523c507ea558bd570805555b0f283))
- **ui:** Read the Custom Elements Manifest in the package smoke test (by @ChristopherVR) ([15094ec](https://github.com/ChristopherVR/ooxml/commit/15094ecfe9fb69241d834932c2fd185668df193e))

## [0.25.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.25.0) - 2026-10-05

### Features

- **ui:** Let a ribbon panel hide its tab with data-tab-hidden (by @ChristopherVR) ([3bd9325](https://github.com/ChristopherVR/ooxml/commit/3bd9325e920e8049774a4b0894a7736ec244cdaf))
- **ui:** Add an actions slot to the title bar (by @ChristopherVR) ([65f1fea](https://github.com/ChristopherVR/ooxml/commit/65f1feac6dcb5cf7200247cfff28180c2bb36d38))

## [0.24.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.24.0) - 2026-10-04

### Features

- **ui:** Let products name the dialog close button (by @ChristopherVR) ([741bdcc](https://github.com/ChristopherVR/ooxml/commit/741bdcc2966d7ee1ad0718b96e49cacdbd44f8e5))
- **ui:** Let a status-bar button be disabled (by @ChristopherVR) ([2061ac6](https://github.com/ChristopherVR/ooxml/commit/2061ac613333a02f1eda16643c8cdb988832c29f))

## [0.23.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.23.0) - 2026-10-04

### Features

- **ui:** Show a shortcut hint on controlled context-menu rows (by @ChristopherVR) ([b3fd10a](https://github.com/ChristopherVR/ooxml/commit/b3fd10a2e1ed09addae70244c26d63dfb2fe3339))

## [0.22.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.22.0) - 2026-10-04

### Features

- **ui:** Let controlled context-menu rows carry a tooltip (by @ChristopherVR) ([c4af213](https://github.com/ChristopherVR/ooxml/commit/c4af213d78042caa52c5799be8457241e79524c4))
- **ui:** Let products name the zoom slider buttons and range (by @ChristopherVR) ([5beb442](https://github.com/ChristopherVR/ooxml/commit/5beb44256cd5129594ff4b9c82b1c9546cf9ca42))

## [0.21.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.21.0) - 2026-10-04

### Features

- **teams:** Add the team-workspace logic area (by @ChristopherVR) ([c3cca75](https://github.com/ChristopherVR/ooxml/commit/c3cca752c7833b1e1f318c0c67287c5d0bff3a9e))
- **ui:** Build every element as a Lit class with a sibling stylesheet (by @ChristopherVR) ([9e64958](https://github.com/ChristopherVR/ooxml/commit/9e6495863fbd50fb4be5e15dd1f3322bcab74e39))

### Bug Fixes

- **ui:** Keep attribute-only inputs and the popup contract of the viewers (by @ChristopherVR) ([21dcd34](https://github.com/ChristopherVR/ooxml/commit/21dcd34580d74fd1be06dc654b9a024522c7018d))
- **ui:** Give the gallery a slot for its light-DOM tiles (by @ChristopherVR) ([829270a](https://github.com/ChristopherVR/ooxml/commit/829270a845229b82f0bc00b067142de3d30d3813))
- **ui:** Render detached elements safely and keep subclass accessors out of Lit (by @ChristopherVR) ([36bcb29](https://github.com/ChristopherVR/ooxml/commit/36bcb296d565dde79a57c9cfb0d13b01cf78b7b1))

### Dependencies

- **deps:** Update all dependencies (by @ChristopherVR) ([d13b03a](https://github.com/ChristopherVR/ooxml/commit/d13b03ad9cb10c74655d699e7799d11aca4b30a0))

## [0.20.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.20.0) - 2026-10-04

### Features

- **ui:** Add the shared office-ui-gallery (by @ChristopherVR) ([720030d](https://github.com/ChristopherVR/ooxml/commit/720030d9ffbb9b0e45a6f1f96ed6739c4645dbd2))

## [0.19.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.19.0) - 2026-10-04

### Features

- **ui:** Add the shared office-ui-ribbon-section (by @ChristopherVR) ([8224de3](https://github.com/ChristopherVR/ooxml/commit/8224de33d6c945c112ce605ee6647f7e4c5dbff3))

## [0.18.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.18.2) - 2026-10-04

### Bug Fixes

- **ui:** Keep unchanged icon paths so a pressed button still clicks (by @ChristopherVR) ([aa9a613](https://github.com/ChristopherVR/ooxml/commit/aa9a6135067a7889464a0236763e9a566757187c))

## [0.18.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.18.1) - 2026-10-04

### Bug Fixes

- **ui:** Keep status bar clusters named while hidden (by @ChristopherVR) ([a60a0cf](https://github.com/ChristopherVR/ooxml/commit/a60a0cfef12cdaf131dfe19365b00583c22249d6))

## [0.18.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.18.0) - 2026-10-04

### Features

- **ui:** Add a controlled mode to office-ui-status-bar (by @ChristopherVR) ([cd96bb5](https://github.com/ChristopherVR/ooxml/commit/cd96bb55d407d2f5b8d95b80bda36ee33f68c005))

## [0.17.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.17.0) - 2026-10-04

### Features

- **ui:** Add the shared office-ui-title-bar (by @ChristopherVR) ([f0468b5](https://github.com/ChristopherVR/ooxml/commit/f0468b5e09291780b3b76246b468a86540bb8a51))

## [0.16.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.16.3) - 2026-10-04

### Bug Fixes

- **ui:** Draw a real switch knob and keep title bar search focus (by @ChristopherVR) ([1a28afd](https://github.com/ChristopherVR/ooxml/commit/1a28afd6a3dd867ed058c7141906184d2f4790bb))

## [0.16.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.16.2) - 2026-10-04

### Bug Fixes

- **ui:** Read an empty string as true in boolean properties (by @ChristopherVR) ([236cdce](https://github.com/ChristopherVR/ooxml/commit/236cdce367e911c8a826e0299e3e7048a59d8e81))

## [0.16.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.16.1) - 2026-10-04

### Bug Fixes

- **ui:** Keep internal fields out of framework property assignment (by @ChristopherVR) ([f66b5aa](https://github.com/ChristopherVR/ooxml/commit/f66b5aa7ef381144a64f67dd076df78faa83e1c8))

## [0.16.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.16.0) - 2026-10-04

### Features

- **ui:** Merge the controlled pptx context menu and load from require (by @ChristopherVR) ([213083b](https://github.com/ChristopherVR/ooxml/commit/213083bb83bff467445f920057053c606add99e7))

## [0.15.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.15.0) - 2026-10-03

### Features

- **ui:** Add ribbon command sizes, badges and group collapse (by @ChristopherVR) ([dbfb89e](https://github.com/ChristopherVR/ooxml/commit/dbfb89ecbd16b382642b349f33b2cb336c86985f))

## [0.14.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.14.0) - 2026-10-03

### Features

- **ui:** Move the declarative select from pptx-viewer (by @ChristopherVR) ([5e90b46](https://github.com/ChristopherVR/ooxml/commit/5e90b46c6a87c11e9a2485a8899b79275d2ef0a4))

## [0.13.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.13.0) - 2026-10-03

### Features

- **ui:** Make every control token based (by @ChristopherVR) ([5658df9](https://github.com/ChristopherVR/ooxml/commit/5658df98344d074ae10a247be19e296049edec3f))

## [0.12.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.12.0) - 2026-10-03

### Features

- **ui:** Expose checkbox and switch metrics as tokens (by @ChristopherVR) ([778431c](https://github.com/ChristopherVR/ooxml/commit/778431c1d9119d198cda35ecce03d3419a95ed05))

## [0.11.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.11.0) - 2026-10-03

### Features

- **ui:** Move shared office chrome controls from pptx-viewer (by @ChristopherVR) ([4fd820e](https://github.com/ChristopherVR/ooxml/commit/4fd820e06f2ca740532ea55678dd429d9584b874))

## [0.10.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.10.2) - 2026-10-03

### Bug Fixes

- **ui:** Stack backstage items in one column (by @ChristopherVR) ([23fd1cb](https://github.com/ChristopherVR/ooxml/commit/23fd1cb2e9ff3eccfc29b40c41e9599585a35f9b))

## [0.10.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.10.1) - 2026-10-03

### Bug Fixes

- **ui:** Step ribbon tabs from the focused tab (by @ChristopherVR) ([efe1a96](https://github.com/ChristopherVR/ooxml/commit/efe1a96934b699b0d37d69a2ea756ccbdbc16a26))

## [0.10.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.10.0) - 2026-10-03

### Features

- **ui:** Add office ribbon, backstage, find bar, ruler and print preview (by @ChristopherVR) ([c7d47f5](https://github.com/ChristopherVR/ooxml/commit/c7d47f545876c793d2fc965f8db252f172bc1d5c))

## [0.9.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.9.1) - 2026-10-03

## [0.9.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.9.0) - 2026-10-03

### Features

- **ui:** Add office options dialog and account profile (by @ChristopherVR) ([7c75493](https://github.com/ChristopherVR/ooxml/commit/7c75493d55743d0adbb466377f94f4115bee42c4))

## [0.8.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.8.0) - 2026-10-03

### Features

- **ui:** Add office keytips for keyboard ribbon access (by @ChristopherVR) ([29fbada](https://github.com/ChristopherVR/ooxml/commit/29fbadadf4843f3f9ccdfea944dcf9d41c19cf9c))

## [0.7.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.7.0) - 2026-10-03

### Features

- **ui:** Rank tell me results and show where commands live (by @ChristopherVR) ([1f2284e](https://github.com/ChristopherVR/ooxml/commit/1f2284eb47c579f4c417b0dda29a2055c506df99))

## [0.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.6.0) - 2026-10-03

### Features

- **ui:** Add office tell me command search (by @ChristopherVR) ([1b0db43](https://github.com/ChristopherVR/ooxml/commit/1b0db4335dcde1a74995c6ca19810db4df2337dd))

## [0.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.5.0) - 2026-10-03

### Features

- **ui:** Add context menu, menu separator and tab strip add button (by @ChristopherVR) ([69b3cb4](https://github.com/ChristopherVR/ooxml/commit/69b3cb4fd38e175ec1f34b64a3c190b755678d35))

## [0.4.1](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.4.1) - 2026-10-03

## [0.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.4.0) - 2026-10-03

### Features

- **ui:** Add icon-only menu buttons and keep menus on screen (by @ChristopherVR) ([410d508](https://github.com/ChristopherVR/ooxml/commit/410d50801b39e52dd90c3a4bc9158127d8e9497d))

## [0.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.3.0) - 2026-10-03

### Features

- **ui:** Add menu button, ribbon stack, launcher and office glyphs (by @ChristopherVR) ([83c8341](https://github.com/ChristopherVR/ooxml/commit/83c8341f39fdd7fdd1574954627340a5b8f3f752))

## [0.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.2.0) - 2026-10-03

### Features

- **ui:** Add zoom slider and document tab strip controls (by @ChristopherVR) ([9842596](https://github.com/ChristopherVR/ooxml/commit/98425968ba4d10ecca756e34aa8e21fb5618a0c8))

## [0.1.12](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.12) - 2026-10-03

## [0.1.11](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.11) - 2026-10-03

### Documentation

- **packages:** Align npm readmes with powerpoint structure (by @ChristopherVR) ([52d33d4](https://github.com/ChristopherVR/ooxml/commit/52d33d4c58f4cfac7e47df3c890168ca8542752b))

## [0.1.10](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.10) - 2026-10-03

### Chores

- **style:** Format existing docs and package configuration (by @ChristopherVR) ([09a7466](https://github.com/ChristopherVR/ooxml/commit/09a7466e8289e8f1cd0165e7830138f73b93fcf2))

## [0.1.9](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.9) - 2026-10-03

## [0.1.8](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.8) - 2026-10-03

## [0.1.7](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.7) - 2026-10-03

## [0.1.6](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.6) - 2026-10-03

## [0.1.5](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.5) - 2026-10-03

## [0.1.4](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.4) - 2026-10-03

## [0.1.3](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.3) - 2026-10-02

## [0.1.2](https://github.com/ChristopherVR/ooxml/releases/tag/ooxml-ui@0.1.2) - 2026-10-02

## [0.1.0](https://github.com/ChristopherVR/ooxml-core/releases/tag/@christophervr/office-ui@0.1.0) - 2026-10-01

### Features

- **ui:** Add the first office-ui controls, theme, presence and SmartArt (by @ChristopherVR) ([357f7ba](https://github.com/ChristopherVR/ooxml-core/commit/357f7bafc298d6a32727d29a82a8c6a6b441a85d))

### Bug Fixes

- **ci:** Keep the UI's core range stable so releases can install (by @ChristopherVR) ([70b3cea](https://github.com/ChristopherVR/ooxml-core/commit/70b3cea8c0715996275a775c42f1a9b8eadd72bb))

### Chores

- **ui:** Scaffold the @christophervr/office-ui workspace package (by @ChristopherVR) ([6bb6ddd](https://github.com/ChristopherVR/ooxml-core/commit/6bb6ddd0e1bd3594996810639232070239b225a4))
