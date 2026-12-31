# Changelog

## [0.20.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.20.0...v0.20.1) (2026-12-31)


### Bug Fixes

* **deps:** patch glob and minimatch advisories, bump @chrischall/mcp-utils to 3.17.2 ([#203](https://github.com/chrischall/microsoft-teams-mcp/issues/203)) ([985e26c](https://github.com/chrischall/microsoft-teams-mcp/commit/985e26cac3f0a96479404d6bdaef1208a2c82217))

## [0.20.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.19.2...v0.20.0) (2026-12-28)


### Features

* list new meeting recordings, and show the Teams preview of images SharePoint refuses ([#200](https://github.com/chrischall/microsoft-teams-mcp/issues/200)) ([c613bf2](https://github.com/chrischall/microsoft-teams-mcp/commit/c613bf2bc9b530f2324e5398668feef380175b02))


### Bug Fixes

* **deps:** bump @fetchproxy/server to 3.10.0 and fast-xml-parser to 5.12.2 ([#202](https://github.com/chrischall/microsoft-teams-mcp/issues/202)) ([dc0cd21](https://github.com/chrischall/microsoft-teams-mcp/commit/dc0cd213d9360d1e9d938fd13370404d7ef2b5b6))

## [0.19.2](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.19.1...v0.19.2) (2026-12-23)


### Bug Fixes

* **deps:** bump @chrischall/mcp-utils to 3.17.1 ([#197](https://github.com/chrischall/microsoft-teams-mcp/issues/197)) ([ba01a74](https://github.com/chrischall/microsoft-teams-mcp/commit/ba01a74bba3d265940f6950a44bc18008ca551b3))
* **read:** message links open the right message in Teams ([#199](https://github.com/chrischall/microsoft-teams-mcp/issues/199)) ([52b1bcd](https://github.com/chrischall/microsoft-teams-mcp/commit/52b1bcdd235fccddcf2e9b4cccaf4b3d2d77af17))

## [0.19.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.19.0...v0.19.1) (2026-12-21)


### Bug Fixes

* **deps:** bump the production-dependencies group with 3 updates ([#194](https://github.com/chrischall/microsoft-teams-mcp/issues/194)) ([d478d34](https://github.com/chrischall/microsoft-teams-mcp/commit/d478d3429269f9561ae3bb5ef34525ab282cabb7))

## [0.19.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.18.0...v0.19.0) (2026-12-18)


### Features

* clearer message search, visible paragraph gaps, and renewable confirmations ([#188](https://github.com/chrischall/microsoft-teams-mcp/issues/188)) ([a9a1313](https://github.com/chrischall/microsoft-teams-mcp/commit/a9a131327bd9931faa80c116173d45e08c2c9f8c))


### Bug Fixes

* **search:** always report substrate.since, null when all history was searched ([#191](https://github.com/chrischall/microsoft-teams-mcp/issues/191)) ([f0dd8aa](https://github.com/chrischall/microsoft-teams-mcp/commit/f0dd8aa77c562bad327bb6b5b552aca993a974ff))

## [0.18.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.17.0...v0.18.0) (2026-12-15)


### Features

* **chats:** start a 1:1 chat with someone you have never messaged ([#186](https://github.com/chrischall/microsoft-teams-mcp/issues/186)) ([9b887f3](https://github.com/chrischall/microsoft-teams-mcp/commit/9b887f38a4bf93ed8a8dccde5036d41142424368))


### Bug Fixes

* **deps:** bump unpdf from 2.2.3 to 3.0.0 in the production-majors group ([#184](https://github.com/chrischall/microsoft-teams-mcp/issues/184)) ([c99e902](https://github.com/chrischall/microsoft-teams-mcp/commit/c99e90219b693815af2ff7505e5198da2319c507))
* **deps:** patch glob and unzipper security advisories, and support unpdf 3 via mcp-utils 3.14 ([#187](https://github.com/chrischall/microsoft-teams-mcp/issues/187)) ([dc87b69](https://github.com/chrischall/microsoft-teams-mcp/commit/dc87b69e5887999512547f00cb581b7c0eeda5cf))

## [0.17.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.16.0...v0.17.0) (2026-12-09)


### Features

* **attachments:** save to a chosen folder without duplicates, sync exports from an exclusive bound, reject unknown arguments ([#178](https://github.com/chrischall/microsoft-teams-mcp/issues/178)) ([0b5ee94](https://github.com/chrischall/microsoft-teams-mcp/commit/0b5ee943f7be86c082b7a12234b932d2b498d511))
* **read:** message links, kind/pick, deleted flags, team names and named chat members ([#176](https://github.com/chrischall/microsoft-teams-mcp/issues/176)) ([70d6585](https://github.com/chrischall/microsoft-teams-mcp/commit/70d6585c643fcc1ddd52be4f2376d94de434795d))
* **send:** tables, header spacing, ticket links, [@everyone](https://github.com/everyone) and token-only confirm ([#179](https://github.com/chrischall/microsoft-teams-mcp/issues/179)) ([571cf91](https://github.com/chrischall/microsoft-teams-mcp/commit/571cf919fe4cda6598f9e66e28ace72360601948))


### Bug Fixes

* adopt mcp-utils 3.13 shared kit (brief view, mint hints, bridge port) ([#173](https://github.com/chrischall/microsoft-teams-mcp/issues/173)) ([f4f5f8a](https://github.com/chrischall/microsoft-teams-mcp/commit/f4f5f8a5493ec7776569f0bffbd02a9c9ab90f1b))
* **read:** accept message links on teams.cloud.microsoft ([#181](https://github.com/chrischall/microsoft-teams-mcp/issues/181)) ([c7ee36b](https://github.com/chrischall/microsoft-teams-mcp/commit/c7ee36b314779b874002e92f45fb176bc3d30a64))

## [0.16.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.15.2...v0.16.0) (2026-12-04)


### Features

* **meetings:** find a meeting's Teams chat from its Outlook event ([#169](https://github.com/chrischall/microsoft-teams-mcp/issues/169)) ([c0b5488](https://github.com/chrischall/microsoft-teams-mcp/commit/c0b5488816d16232b9dcf12d6cecd70a0966ac28))


### Bug Fixes

* **meetings:** find the exact meeting chat even when a series match is read first ([#172](https://github.com/chrischall/microsoft-teams-mcp/issues/172)) ([178bfa3](https://github.com/chrischall/microsoft-teams-mcp/commit/178bfa3403d10082a61c30654a3d5b90a279218f))

## [0.15.2](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.15.1...v0.15.2) (2026-12-04)


### Bug Fixes

* **attachments:** honour a small max_bytes and keep export's too-large hint accurate ([#168](https://github.com/chrischall/microsoft-teams-mcp/issues/168)) ([f3fb5be](https://github.com/chrischall/microsoft-teams-mcp/commit/f3fb5be3b86c505d47c81fda446555f9a6af2b50))
* **attachments:** save a large shared file instead of fetching and discarding it ([#163](https://github.com/chrischall/microsoft-teams-mcp/issues/163)) ([4fdac76](https://github.com/chrischall/microsoft-teams-mcp/commit/4fdac7642c5c60bd21962ab7eebc130ea3927d76))
* **participants:** read chat members for titled group chats ([#164](https://github.com/chrischall/microsoft-teams-mcp/issues/164)) ([ad94142](https://github.com/chrischall/microsoft-teams-mcp/commit/ad94142720e0c7e77bca8ec22e8ca82e35f93389))

## [0.15.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.15.0...v0.15.1) (2026-12-02)


### Bug Fixes

* **browser:** open tabs in the default browser or TEAMS_BROWSER, not always Chrome ([#160](https://github.com/chrischall/microsoft-teams-mcp/issues/160)) ([8e01f23](https://github.com/chrischall/microsoft-teams-mcp/commit/8e01f239071ceb0b7fd70c09a287079dd169e8c1))

## [0.15.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.14.0...v0.15.0) (2026-12-02)


### Features

* **group-chat:** post the first message when creating a group chat, and prefer the exact 1:1 when sending ([#152](https://github.com/chrischall/microsoft-teams-mcp/issues/152)) ([88c2eb2](https://github.com/chrischall/microsoft-teams-mcp/commit/88c2eb2df245d1efee43467f8251aac3933f3c45))
* **people:** look up a colleague's profile card with teams_get_profile ([#150](https://github.com/chrischall/microsoft-teams-mcp/issues/150)) ([47c0d5e](https://github.com/chrischall/microsoft-teams-mcp/commit/47c0d5e5fc899225a9f8b1446507bbfce83f1b3d))
* **send:** attach files to teams_send_message and teams_edit_message ([#148](https://github.com/chrischall/microsoft-teams-mcp/issues/148)) ([1e007d3](https://github.com/chrischall/microsoft-teams-mcp/commit/1e007d3bffe19652c783e6c64dce326487a7c2fd))
* **sharepoint:** open a shared file's link in Chrome when the browser needs to sign in ([#145](https://github.com/chrischall/microsoft-teams-mcp/issues/145)) ([4b2f0cc](https://github.com/chrischall/microsoft-teams-mcp/commit/4b2f0cccb6ed6b8454ef9ccb8bfeb45cf4314f29))


### Bug Fixes

* **auth:** say when to act during a token capture, report its step, and add teams_token_status ([#151](https://github.com/chrischall/microsoft-teams-mcp/issues/151)) ([27c751b](https://github.com/chrischall/microsoft-teams-mcp/commit/27c751be1ffefc523a7e71eec4848f44c20080af)), closes [#153](https://github.com/chrischall/microsoft-teams-mcp/issues/153)
* **channels:** return a flat message list for channel reads and warn about unmatched [@mentions](https://github.com/mentions) ([#154](https://github.com/chrischall/microsoft-teams-mcp/issues/154)) ([3eae866](https://github.com/chrischall/microsoft-teams-mcp/commit/3eae866b44a188a107b1a088823f6664a1db10b5))
* **deps:** patch uuid and cross-spawn security advisories ([#149](https://github.com/chrischall/microsoft-teams-mcp/issues/149)) ([dabcfb8](https://github.com/chrischall/microsoft-teams-mcp/commit/dabcfb87ed0e47ce7071bab5859770d1a401a6de))
* **export:** refuse sender_email with markdown exports instead of looking up emails it never shows ([#156](https://github.com/chrischall/microsoft-teams-mcp/issues/156)) ([e81e663](https://github.com/chrischall/microsoft-teams-mcp/commit/e81e663e279c967184f458ded6d822cc5f6af02b))
* **sharepoint:** fetch several shared files at once without losing one to a 30s timeout ([#147](https://github.com/chrischall/microsoft-teams-mcp/issues/147)) ([9a8e50d](https://github.com/chrischall/microsoft-teams-mcp/commit/9a8e50da0387871c574dc12acda44d2f7975c979))


### Documentation

* **group-chat:** say the retry guard keys on people and topic, not the message ([#159](https://github.com/chrischall/microsoft-teams-mcp/issues/159)) ([6ef008d](https://github.com/chrischall/microsoft-teams-mcp/commit/6ef008d3b091a4648a73842c5e82f7c7b623731b))

## [0.14.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.13.1...v0.14.0) (2026-11-30)


### Features

* **sharepoint:** read shared SharePoint files via browser download ([#140](https://github.com/chrischall/microsoft-teams-mcp/issues/140)) ([5eb5249](https://github.com/chrischall/microsoft-teams-mcp/commit/5eb5249be84fb16378159bf48bb9d1ad656aa36b))


### Bug Fixes

* **deps:** bump fast-xml-parser from 5.12.0 to 5.12.1 in the production-dependencies group ([#133](https://github.com/chrischall/microsoft-teams-mcp/issues/133)) ([3308f19](https://github.com/chrischall/microsoft-teams-mcp/commit/3308f19df0111fc27acfed7b4bd5b9f5910b815f))
* **deps:** bump unpdf from 2.1.0 to 2.2.1 in the production-dependencies group ([#135](https://github.com/chrischall/microsoft-teams-mcp/issues/135)) ([4bb6374](https://github.com/chrischall/microsoft-teams-mcp/commit/4bb6374eb44016cf3fcd6867af8e69e86692321f))
* **sharepoint:** fail fast on a shared file the account cannot open ([#144](https://github.com/chrischall/microsoft-teams-mcp/issues/144)) ([924ced8](https://github.com/chrischall/microsoft-teams-mcp/commit/924ced8bc979e1aa789e04f53f64cadac45ae998))
* **sharepoint:** never return a sign-in or access-denied page as a shared file ([#142](https://github.com/chrischall/microsoft-teams-mcp/issues/142)) ([9063ea2](https://github.com/chrischall/microsoft-teams-mcp/commit/9063ea232463a14eb69385031eae8ba917da4211))
* **sharepoint:** reject other Office services' tokens in the audience guard ([#143](https://github.com/chrischall/microsoft-teams-mcp/issues/143)) ([d14146d](https://github.com/chrischall/microsoft-teams-mcp/commit/d14146ddb7b9d91c984a5a36398980a305cb758a))

## [0.13.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.13.0...v0.13.1) (2026-11-12)


### Bug Fixes

* **messages:** say what a sent message quotes, and warn when reply_to is set ([#130](https://github.com/chrischall/microsoft-teams-mcp/issues/130)) ([a1639d3](https://github.com/chrischall/microsoft-teams-mcp/commit/a1639d33925a6259d549accd845ff274e8d1a44f))

## [0.13.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.12.0...v0.13.0) (2026-11-12)


### Features

* **attachments:** read PDF, Excel and PowerPoint files as Markdown, CSV and images ([#129](https://github.com/chrischall/microsoft-teams-mcp/issues/129)) ([f35b05e](https://github.com/chrischall/microsoft-teams-mcp/commit/f35b05e0a38831cc16a99e258146187f4b7ef78e))


### Bug Fixes

* **attachments:** download a shared file whose name has a Unicode space ([#127](https://github.com/chrischall/microsoft-teams-mcp/issues/127)) ([894e77f](https://github.com/chrischall/microsoft-teams-mcp/commit/894e77f905c2bf9311586400786d9bf464e27894))

## [0.12.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.11.0...v0.12.0) (2026-11-11)


### Features

* **messages:** send and read rich text, and edit or delete your own messages ([#122](https://github.com/chrischall/microsoft-teams-mcp/issues/122)) ([258677a](https://github.com/chrischall/microsoft-teams-mcp/commit/258677a71e7df2a83e39b78101b9649d16894563))


### Bug Fixes

* **messages:** drop hidden text and read lists, tables and links more cleanly ([#126](https://github.com/chrischall/microsoft-teams-mcp/issues/126)) ([a0b9d34](https://github.com/chrischall/microsoft-teams-mcp/commit/a0b9d34c9b4b97c46352aab5529e05b380a7f037))
* **messages:** edit a message whose only change is who a mention points to ([#125](https://github.com/chrischall/microsoft-teams-mcp/issues/125)) ([5c32b01](https://github.com/chrischall/microsoft-teams-mcp/commit/5c32b0142fe3672f1f7e8293df1c245e9457c429))

## [0.11.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.10.0...v0.11.0) (2026-11-10)


### Features

* **meetings:** read meeting recaps — recordings, notes, attendance and shared files ([#120](https://github.com/chrischall/microsoft-teams-mcp/issues/120)) ([3628f90](https://github.com/chrischall/microsoft-teams-mcp/commit/3628f90d6dac70f9e8967ef7c5ddff788c70e674))

## [0.10.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.9.0...v0.10.0) (2026-11-09)


### Features

* **chats:** create group chats ([#118](https://github.com/chrischall/microsoft-teams-mcp/issues/118)) ([40b6e1b](https://github.com/chrischall/microsoft-teams-mcp/commit/40b6e1bdf99a7b0fbf7f888ad52b5a6daf261e3c))

## [0.9.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.7...v0.9.0) (2026-11-09)


### Features

* **attachments:** save attachments to disk, match names loosely, and use one SharePoint token for every host ([#113](https://github.com/chrischall/microsoft-teams-mcp/issues/113)) ([13bc817](https://github.com/chrischall/microsoft-teams-mcp/commit/13bc817da7c6c94416f3f50ef7626fa62c5ab7b3))
* **chats:** add people to, remove people from, and rename group chats ([#116](https://github.com/chrischall/microsoft-teams-mcp/issues/116)) ([d76e717](https://github.com/chrischall/microsoft-teams-mcp/commit/d76e717d4c9b3fc55d68f04270eb6682aa09326c))
* **chats:** find people to add or remove by email, or by name from the Teams directory ([#117](https://github.com/chrischall/microsoft-teams-mcp/issues/117)) ([fa6abd8](https://github.com/chrischall/microsoft-teams-mcp/commit/fa6abd8bcec1cfe30ae74b181aec8b694c4e0c99))


### Bug Fixes

* **chats:** stop a chat that changes mid-listing from being found twice by name ([#115](https://github.com/chrischall/microsoft-teams-mcp/issues/115)) ([db780e2](https://github.com/chrischall/microsoft-teams-mcp/commit/db780e2d1aca4e235267f8e2073f3659523c6a41))

## [0.8.7](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.6...v0.8.7) (2026-11-09)


### Bug Fixes

* **attachments:** tell users to reload Teams when a SharePoint token is needed ([#108](https://github.com/chrischall/microsoft-teams-mcp/issues/108)) ([6420eea](https://github.com/chrischall/microsoft-teams-mcp/commit/6420eea04b2f2c12866d001e879150739f52a26a))
* **deps:** bump runtime and dev dependencies ([#112](https://github.com/chrischall/microsoft-teams-mcp/issues/112)) ([e3fcfb0](https://github.com/chrischall/microsoft-teams-mcp/commit/e3fcfb067f1c8d294bdb79f12dba5daca198d483))

## [0.8.6](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.5...v0.8.6) (2026-11-09)


### Bug Fixes

* **bridge:** open only the Teams tab and report why a shared file could not be fetched ([#105](https://github.com/chrischall/microsoft-teams-mcp/issues/105)) ([c953a4d](https://github.com/chrischall/microsoft-teams-mcp/commit/c953a4dcf227b42e4fb5168f5fcd716c514bea35))

## [0.8.5](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.4...v0.8.5) (2026-11-07)


### Bug Fixes

* **deps:** upgrade @chrischall/mcp-utils to 3.7.2 so uploads carry only the file's bytes ([#103](https://github.com/chrischall/microsoft-teams-mcp/issues/103)) ([0954f86](https://github.com/chrischall/microsoft-teams-mcp/commit/0954f862371f467770e1af92c2582da64bd9c036))

## [0.8.4](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.3...v0.8.4) (2026-11-06)


### Bug Fixes

* **attachments:** return large Teams attachments as a download link instead of an over-limit inline blob ([#98](https://github.com/chrischall/microsoft-teams-mcp/issues/98)) ([9d90e95](https://github.com/chrischall/microsoft-teams-mcp/commit/9d90e957c988fe70dc87c749a56d25b889cf78c2))

## [0.8.3](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.2...v0.8.3) (2026-11-06)


### Bug Fixes

* **export:** keep the resume cursor short for whole-account exports ([#96](https://github.com/chrischall/microsoft-teams-mcp/issues/96)) ([1a55102](https://github.com/chrischall/microsoft-teams-mcp/commit/1a551025282c029ba1b66baf948af1799d2a4ef0))

## [0.8.2](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.1...v0.8.2) (2026-11-04)


### Bug Fixes

* **transcript:** name the expired recording, its play_url and the others to try ([#94](https://github.com/chrischall/microsoft-teams-mcp/issues/94)) ([82d2a51](https://github.com/chrischall/microsoft-teams-mcp/commit/82d2a51557e5964d714fc45a4baf8daf1323f2ac))

## [0.8.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.8.0...v0.8.1) (2026-11-04)


### Bug Fixes

* **brief:** align the brief view with the fleet contract ([#91](https://github.com/chrischall/microsoft-teams-mcp/issues/91)) ([8f40651](https://github.com/chrischall/microsoft-teams-mcp/commit/8f4065142b527bc4ed63d4dcda9ed2cdc1ba137b))

## [0.8.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.7.0...v0.8.0) (2026-11-04)


### Features

* context-group hints, a brief view on the changed-conversations read ([#88](https://github.com/chrischall/microsoft-teams-mcp/issues/88)) ([34e7492](https://github.com/chrischall/microsoft-teams-mcp/commit/34e749227352a9c9f34babc050832cc368b1f35a))
* **transcript:** get a meeting's transcript, even when its download is disabled ([#90](https://github.com/chrischall/microsoft-teams-mcp/issues/90)) ([f12fd7e](https://github.com/chrischall/microsoft-teams-mcp/commit/f12fd7ea0e622cad7552f45a77ec48c9887d7058))


### Bug Fixes

* **auth:** stop asking to re-pair every time chats, search and files are used ([#89](https://github.com/chrischall/microsoft-teams-mcp/issues/89)) ([7c00eba](https://github.com/chrischall/microsoft-teams-mcp/commit/7c00eba9e69581718165238aa340d8b3d49e4b11))
* **deps:** bump the production-dependencies group across 1 directory with 2 updates ([#87](https://github.com/chrischall/microsoft-teams-mcp/issues/87)) ([bb25b1a](https://github.com/chrischall/microsoft-teams-mcp/commit/bb25b1afe5223969fb2fd7e38b7da57bf3d8c4cc))
* **deps:** bump the production-dependencies group with 3 updates ([#84](https://github.com/chrischall/microsoft-teams-mcp/issues/84)) ([7708b15](https://github.com/chrischall/microsoft-teams-mcp/commit/7708b15363f71e6d30c09c9f2fe714f915f443e0))

## [0.7.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.6.2...v0.7.0) (2026-10-20)


### ⚠ BREAKING CHANGES

* **tools:** rename tools to the list/get naming rule ([#82](https://github.com/chrischall/microsoft-teams-mcp/issues/82))

### Features

* **export:** bulk-export Teams chats and channels to local files or a download link ([#83](https://github.com/chrischall/microsoft-teams-mcp/issues/83)) ([1043612](https://github.com/chrischall/microsoft-teams-mcp/commit/10436124da6c40a63f54695ddfd96136c4617e1f))
* **titles:** name every conversation in results; untitled group chats get a stable participant name ([#81](https://github.com/chrischall/microsoft-teams-mcp/issues/81)) ([21457d6](https://github.com/chrischall/microsoft-teams-mcp/commit/21457d67fd29c314ad5036f4f990ed7364f88129))
* **tools:** rename tools to the list/get naming rule ([#82](https://github.com/chrischall/microsoft-teams-mcp/issues/82)) ([c7df133](https://github.com/chrischall/microsoft-teams-mcp/commit/c7df133b0faddfe22d719d6ed9eb62be37817671))


### Bug Fixes

* **deps:** bump dotenv from 18.0.7 to 18.0.8 in the production-dependencies group ([#78](https://github.com/chrischall/microsoft-teams-mcp/issues/78)) ([3467bb1](https://github.com/chrischall/microsoft-teams-mcp/commit/3467bb15304ac4ae2cb7387778d73641b6d2e662))


### Documentation

* **mint:** add sample prompts for the public catalog ([#80](https://github.com/chrischall/microsoft-teams-mcp/issues/80)) ([9f3d282](https://github.com/chrischall/microsoft-teams-mcp/commit/9f3d282f9948bebecbd6b3fdb83b60d66ab44e78))

## [0.6.2](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.6.1...v0.6.2) (2026-10-17)


### Refactor

* **auth:** capture and cache browser tokens through mcp-utils 3.1 ([#74](https://github.com/chrischall/microsoft-teams-mcp/issues/74)) ([e7ce033](https://github.com/chrischall/microsoft-teams-mcp/commit/e7ce03392e2378a20c3c231fe1d9b62f335a816e))

## [0.6.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.6.0...v0.6.1) (2026-10-16)


### Bug Fixes

* **attachment:** allow SharePoint in hosted egress and name an egress refusal plainly ([#70](https://github.com/chrischall/microsoft-teams-mcp/issues/70)) ([e20f9ff](https://github.com/chrischall/microsoft-teams-mcp/commit/e20f9ffbf2b1174f106b14b3388cda0a1e0886bb))
* **plugin:** launch the published package so marketplace installs start ([#72](https://github.com/chrischall/microsoft-teams-mcp/issues/72)) ([adb947c](https://github.com/chrischall/microsoft-teams-mcp/commit/adb947cf023fb1cae2e96c91cda35bc7b96b0ddc))

## [0.6.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.5.1...v0.6.0) (2026-10-14)


### Features

* **read:** page messages oldest first from a UTC time with a resumable next_from ([#67](https://github.com/chrischall/microsoft-teams-mcp/issues/67)) ([be42375](https://github.com/chrischall/microsoft-teams-mcp/commit/be42375b942298a624884da9a0125ef76b8499dc))


### Bug Fixes

* **deps:** bump the production-dependencies group with 4 updates ([#65](https://github.com/chrischall/microsoft-teams-mcp/issues/65)) ([6fe0960](https://github.com/chrischall/microsoft-teams-mcp/commit/6fe0960988037acb89d7bdbb279a90240c34c465))
* **unread:** keep next_from moving past a conversation too busy to page from a time ([#69](https://github.com/chrischall/microsoft-teams-mcp/issues/69)) ([ea891cc](https://github.com/chrischall/microsoft-teams-mcp/commit/ea891ccc8372f37afc8ea69b3ea49c9873fe9a54))

## [0.5.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.5.0...v0.5.1) (2026-10-12)


### Bug Fixes

* **attachment:** fetch inline images through the Teams gateway when the image store is unreachable ([#63](https://github.com/chrischall/microsoft-teams-mcp/issues/63)) ([93f9a94](https://github.com/chrischall/microsoft-teams-mcp/commit/93f9a94226678f1f995807c6569ff97f5ea73d55))
* **attachment:** name the host and network cause instead of a bare "fetch failed" ([#61](https://github.com/chrischall/microsoft-teams-mcp/issues/61)) ([2f1e508](https://github.com/chrischall/microsoft-teams-mcp/commit/2f1e50854a7b90efb362f8a5e6ef227341e9d658))

## [0.5.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.4.0...v0.5.0) (2026-10-12)


### Features

* **chats:** find chats by activity window, participants and message text; list older unread; skip muted ([#54](https://github.com/chrischall/microsoft-teams-mcp/issues/54)) ([c7387c6](https://github.com/chrischall/microsoft-teams-mcp/commit/c7387c615c716ce34c0176ed1548b8dca3e11e02))
* **read:** cursors, compact/summary formats, multi-conversation reads, local times and teams_get_changes ([#57](https://github.com/chrischall/microsoft-teams-mcp/issues/57)) ([d9ff5ca](https://github.com/chrischall/microsoft-teams-mcp/commit/d9ff5caa4839bdfa0fbe740c2b0ac00d27e749b0))
* **read:** teams_mark_read, and an opt-in mark_read flag on the read tools ([#59](https://github.com/chrischall/microsoft-teams-mcp/issues/59)) ([5ffd7f5](https://github.com/chrischall/microsoft-teams-mcp/commit/5ffd7f561c0dd68313bc44af327043a743575c18))
* **search:** teams_search_messages finds messages across chats and channels ([#60](https://github.com/chrischall/microsoft-teams-mcp/issues/60)) ([5b661eb](https://github.com/chrischall/microsoft-teams-mcp/commit/5b661eb89e52e02aa1b3fd53bc44a3c0871b0159))

## [0.4.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.3.0...v0.4.0) (2026-10-11)


### ⚠ BREAKING CHANGES

* read any Teams chat or channel, catch up on unread, and post and react through the chat-service API ([#42](https://github.com/chrischall/microsoft-teams-mcp/issues/42))

### Features

* **activity:** read the Teams Activity feed through the chat-service API instead of the page ([#48](https://github.com/chrischall/microsoft-teams-mcp/issues/48)) ([a0c29bd](https://github.com/chrischall/microsoft-teams-mcp/commit/a0c29bdb54db22342da612c5c38cc3bf8ea7756f))
* download shared-file attachment contents from SharePoint ([#51](https://github.com/chrischall/microsoft-teams-mcp/issues/51)) ([d72526f](https://github.com/chrischall/microsoft-teams-mcp/commit/d72526f51f9b92cd1ad9caa1c2c60568f1ac3405))
* read any Teams chat or channel, catch up on unread, and post and react through the chat-service API ([#42](https://github.com/chrischall/microsoft-teams-mcp/issues/42)) ([48e36c1](https://github.com/chrischall/microsoft-teams-mcp/commit/48e36c1976279c59f78f0d96616047599ad279f1))


### Bug Fixes

* **attachment:** mark downloaded files content_available; correct capture-host wording ([#53](https://github.com/chrischall/microsoft-teams-mcp/issues/53)) ([de064a9](https://github.com/chrischall/microsoft-teams-mcp/commit/de064a913c7b1b43ab2de64bfbe36dfb1e0a3d3c))
* **chatsvc:** keep newer messages a read boundary would have cut off mid-page ([#45](https://github.com/chrischall/microsoft-teams-mcp/issues/45)) ([aeab941](https://github.com/chrischall/microsoft-teams-mcp/commit/aeab941b0a786db7d63ac2ad85216ee77439f17b))
* **tools:** title untitled group chats by their participants, not the last sender ([#46](https://github.com/chrischall/microsoft-teams-mcp/issues/46)) ([3b299ce](https://github.com/chrischall/microsoft-teams-mcp/commit/3b299cec3b7fcabededc4a5f42be596610616aaf))


### Documentation

* list the 0.4 output changes for anyone scripting against 0.3 ([#50](https://github.com/chrischall/microsoft-teams-mcp/issues/50)) ([1f21265](https://github.com/chrischall/microsoft-teams-mcp/commit/1f21265c6679dfff7be168324fa976fd28e445ae))

## [0.3.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.7...v0.3.0) (2026-10-09)


### Features

* add limit/since to read tools and resolve low-severity audit findings ([#36](https://github.com/chrischall/microsoft-teams-mcp/issues/36)) ([4f12fea](https://github.com/chrischall/microsoft-teams-mcp/commit/4f12fea2c7777f2cffadbe95d813b1f36691c862))


### Bug Fixes

* annotate tools truthfully and sync manifests with the served tools ([#40](https://github.com/chrischall/microsoft-teams-mcp/issues/40)) ([cf3021d](https://github.com/chrischall/microsoft-teams-mcp/commit/cf3021d641144c81c5c4f42165c7d0192438be3f))
* **deps:** bump source-map-js from 1.2.1 to 1.2.2 in the security group across 1 directory ([#39](https://github.com/chrischall/microsoft-teams-mcp/issues/39)) ([3e2914b](https://github.com/chrischall/microsoft-teams-mcp/commit/3e2914b2b88d5d48bb29da95ec76cbc75b8bca17))
* **deps:** update @chrischall/mcp-utils to 3.0.0 ([#38](https://github.com/chrischall/microsoft-teams-mcp/issues/38)) ([5a2b38b](https://github.com/chrischall/microsoft-teams-mcp/commit/5a2b38b8caec2ac280c385da1fcd1030461e2a87))
* point the plugin at its MCP config with the mcpServers key Claude Code reads ([#41](https://github.com/chrischall/microsoft-teams-mcp/issues/41)) ([b0686cb](https://github.com/chrischall/microsoft-teams-mcp/commit/b0686cbe95b35118a6717d5e3b532e76e0c6830b))

## [0.2.7](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.6...v0.2.7) (2026-10-07)


### Bug Fixes

* **deps:** bump the production-dependencies group with 3 updates ([#33](https://github.com/chrischall/microsoft-teams-mcp/issues/33)) ([f87936f](https://github.com/chrischall/microsoft-teams-mcp/commit/f87936fb326cb441d16ebd6c2ac481b3f299fd9d))
* **deps:** pick up mcp-utils 2.15.0 elicitation opt-out and fetchproxy 3.6.0 room-frame fix ([#35](https://github.com/chrischall/microsoft-teams-mcp/issues/35)) ([d99f34f](https://github.com/chrischall/microsoft-teams-mcp/commit/d99f34fabc98d925aff40f8ff4bc6ec7a851739c))

## [0.2.6](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.5...v0.2.6) (2026-10-05)


### Bug Fixes

* **deps:** require @chrischall/mcp-utils 2.14.0 and MCP SDK 2.3.0 ([#29](https://github.com/chrischall/microsoft-teams-mcp/issues/29)) ([9738492](https://github.com/chrischall/microsoft-teams-mcp/commit/973849247e0d40ea35c7e143aa89ef34563c41ed))

## [0.2.5](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.4...v0.2.5) (2026-10-03)


### Bug Fixes

* **deps:** adopt @chrischall/mcp-utils 2.12.0 untrusted-content framing ([#27](https://github.com/chrischall/microsoft-teams-mcp/issues/27)) ([19133c4](https://github.com/chrischall/microsoft-teams-mcp/commit/19133c4c2580d09f1ec05afb504eef0f4f538841))
* **deps:** bump @chrischall/mcp-utils to 2.13.0 ([#28](https://github.com/chrischall/microsoft-teams-mcp/issues/28)) ([2ba35d7](https://github.com/chrischall/microsoft-teams-mcp/commit/2ba35d7e50407ca98719115e79f725e4f97cd152))
* **deps:** bump dotenv from 18.0.2 to 18.0.3 in the production-dependencies group ([#23](https://github.com/chrischall/microsoft-teams-mcp/issues/23)) ([b382d2d](https://github.com/chrischall/microsoft-teams-mcp/commit/b382d2d61954b651d118d29d33455044d59badbb))
* keep credentials and report edge_blocked on CDN/WAF blocks (mcp-utils 2.10.0) ([#26](https://github.com/chrischall/microsoft-teams-mcp/issues/26)) ([0918b21](https://github.com/chrischall/microsoft-teams-mcp/commit/0918b21480b9bd9779e19f542d81f854f7e0c349))
* report CDN/WAF blocks as edge_blocked, not a rejected credential (mcp-utils 2.9.0) ([#25](https://github.com/chrischall/microsoft-teams-mcp/issues/25)) ([29b9f39](https://github.com/chrischall/microsoft-teams-mcp/commit/29b9f39636821c6281f79e06c4ed014b5611b76c))

## [0.2.4](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.3...v0.2.4) (2026-09-27)


### Bug Fixes

* **deps:** move to [@fetchproxy](https://github.com/fetchproxy) 3.4 for ContextMint Bridge errors, capability subsets and managed pins ([#18](https://github.com/chrischall/microsoft-teams-mcp/issues/18)) ([5157712](https://github.com/chrischall/microsoft-teams-mcp/commit/51577127c4b87c98cff2bbe329a7a5c02e1a840c))
* **deps:** move to @chrischall/mcp-utils 2.8 and [@fetchproxy](https://github.com/fetchproxy) 3.4.1 for clearer browser-bridge errors ([#20](https://github.com/chrischall/microsoft-teams-mcp/issues/20)) ([299d297](https://github.com/chrischall/microsoft-teams-mcp/commit/299d29740aa7c6711d056d34ee162b732b64b623))

## [0.2.3](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.2...v0.2.3) (2026-09-24)


### Bug Fixes

* **deps:** bump dotenv from 18.0.1 to 18.0.2 in the production-dependencies group ([#16](https://github.com/chrischall/microsoft-teams-mcp/issues/16)) ([8453fc1](https://github.com/chrischall/microsoft-teams-mcp/commit/8453fc136291fc5d57c90e9462e534bbb5ef5ae9))

## [0.2.2](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.1...v0.2.2) (2026-09-23)


### Bug Fixes

* frame Teams message text as untrusted and say which chat/channel the open tools read ([#13](https://github.com/chrischall/microsoft-teams-mcp/issues/13)) ([e42cec0](https://github.com/chrischall/microsoft-teams-mcp/commit/e42cec08997e240091862e7afeb026f419099fc6))

## [0.2.1](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.2.0...v0.2.1) (2026-09-23)


### Bug Fixes

* **deps:** require zod ^4.6.5 to match @chrischall/mcp-utils 2.4.0 ([#12](https://github.com/chrischall/microsoft-teams-mcp/issues/12)) ([edc9103](https://github.com/chrischall/microsoft-teams-mcp/commit/edc910397df9dec55710402bc84ea1bd4c40a14e))
* **deps:** upgrade @chrischall/mcp-utils to 2.4.0 and @fetchproxy/* to 3.2.0 ([#10](https://github.com/chrischall/microsoft-teams-mcp/issues/10)) ([5466e76](https://github.com/chrischall/microsoft-teams-mcp/commit/5466e766190fca651df9709be1502000acb51c06))

## [0.2.0](https://github.com/chrischall/microsoft-teams-mcp/compare/v0.1.0...v0.2.0) (2026-09-21)


### Features

* add Activity feed tool and restrict bridge to teams.cloud.microsoft ([#5](https://github.com/chrischall/microsoft-teams-mcp/issues/5)) ([e9d953e](https://github.com/chrischall/microsoft-teams-mcp/commit/e9d953e3be000a57b6f7e4d37b3a3b370f45bcf8))


### Bug Fixes

* add teams_get_activity to the packaged manifest's tool roster ([#8](https://github.com/chrischall/microsoft-teams-mcp/issues/8)) ([9f28af4](https://github.com/chrischall/microsoft-teams-mcp/commit/9f28af4a9f6cb5161d9f546ddeda11e1d61d1d4f))

## 0.1.0 (2026-09-21)


### Features

* list Teams/channels and read the currently open channel's posts ([#1](https://github.com/chrischall/microsoft-teams-mcp/issues/1)) ([b6c99b3](https://github.com/chrischall/microsoft-teams-mcp/commit/b6c99b323c7971ad441c28a4a661268b29feafd7))
* read the Teams chat list and the currently open chat's messages ([c8a1396](https://github.com/chrischall/microsoft-teams-mcp/commit/c8a1396f9a745803d133a08575c88089ed61bb6a))


### Bug Fixes

* widen packaging descriptions to cover teams and channels ([#4](https://github.com/chrischall/microsoft-teams-mcp/issues/4)) ([958207e](https://github.com/chrischall/microsoft-teams-mcp/commit/958207ec100ac6b86f9d599ff7e26edc04f3c048))
