# The OpenStage Guide window

A Tauri shell around the program. Everything the program does is done by its local server, which is Node running the program's own code
(`../scripts/project-server.mjs`). This folder is only the window: it starts that server, waits for it to say where it is listening, and
points the window at it. It has no commands for the page to call, and the page it shows is given no access to the machine beyond what the
server allows it. When the window closes the server stops; if the window is killed, the server notices its input has closed and stops.

It is **not part of the program's own dependencies**: installing the repository never fetches the Tauri tools, and the program keeps its two
runtime packages (acorn and jszip). The window is the one place that has more, and it is not needed to use the program in a browser
(`Start OpenStage Guide.cmd` at the top of the repository).

It follows the OpenAssess window (same owner, Apache-2.0), without its Save dialog: a file the program makes (the participant workbook, a
backup) goes to the Downloads folder, and the page says so. Guides are kept in `OpenStage Guides` inside the person's own Documents folder,
wherever Windows has put it.

**Closing the window.** The page saves a moment after each change, and a page that is going away cannot be sure its last request is sent, so the
first request to close is held: the window asks the page (`window.osgClosing`, run by the window itself; there is still no command for the page to
call), the page saves the open guide and tells its server (`/api/closing`), and the server says one line on its output that the window reads
(`OPENSTAGE_CLOSE_READY`, or `OPENSTAGE_CLOSE_HELD` when the guide could not be saved, which keeps the window open with the page's message; closing
it again then leaves anyway). A page that does not answer within five seconds is not waited for. Then the server's input is closed, which it takes as
the end, and it is stopped by force only if it has not gone in two seconds. `tests/program-closing.test.mjs` and `npm run check:closing` try the
server and the page; the window itself was tried on 2026-11-14 with a test build (below).

**Trying the window without touching the guides.** `OPENSTAGE_GUIDES_FOLDER` (a full path) names another guides folder, for trying a build; nothing
else can change where the guides are. Build with `TAURI_CONFIG='{"identifier":"org.openstage.guide.closetest"}'` and `--features tauri/custom-protocol`
to give the test build its own WebView2 profile (the installed program's is `org.openstage.guide`), and set `WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS` to
`--remote-debugging-port=<port>` to drive its page from a script.

## What it needs to build

- Node.js 20 or later (a copy of the one that builds it is carried inside the window, so the computer it is installed on needs nothing)
- Rust with the `x86_64-pc-windows-msvc` toolchain and the Visual Studio C++ build tools
- The Microsoft Edge WebView2 runtime (Windows 11 has it). The setup carries the small WebView2 bootstrapper itself (`webviewInstallMode` `embedBootstrapper` in `src-tauri/tauri.conf.json`), so
  the installer does not download a program while it runs; on a computer without the runtime the bootstrapper fetches it. Building needs a network the first time, to get that bootstrapper.
  After a build, `src-tauri/target/release/nsis/x64/installer.nsi` should say `INSTALLWEBVIEW2MODE "embedBootstrapper"` and the setup should not carry `NSISdl.dll`.

## Building

```
cd shell
npm install
npm run build:exe     # the window on its own: src-tauri/target/release/openstage-guide-shell.exe
npm run build         # the installer too: src-tauri/target/release/bundle/nsis/ (not signed)
python -I tools/build_installer.py --sign   # the signed installer: records the release, builds, signs every program of ours and the setup, checks them, writes the SHA-256
```

`prepare.mjs` runs first and gathers the program's source, the acorn package and a copy of Node into `src-tauri/resources`. The first build
compiles a few hundred Rust crates and takes several minutes. The first installer build downloads the NSIS tools.

The setup this makes is **not signed**. Signing is a separate step with the author's own signing account; until it is done Windows will say the
publisher is unknown. A log of what the window did can be had by setting `OPENSTAGE_GUIDE_SHELL_LOG` to a file name before starting it.

The icons in `src-tauri/icons` are made from the product icon (`public/assets/ribbon-*.png`).

## State (2026-11-15)

**Published: v1.2.1** (2026-12-09, a plain release, the latest: https://github.com/jasonswrench-beep/OpenStageGuide/releases/tag/v1.2.1). `main` and the tag `v1.2.1` (`72204e1`) were pushed with the owner's yes; the Mac workflow (run 48321335464) built `OpenStage-Guide-1.2.1-mac-apple-silicon.dmg`, 47,365,772 bytes, SHA-256 `b10e28fb8475351927532ac0f0c0df3f1da9b7a12c7a56e18f499eeea04939bc`, signed with the Developer ID of Jason Wrench (5TXPT7BQN2) and notarized (its check said `source=Notarized Developer ID`), on the draft it made; the Windows setup below and its `.sha256.txt` were added to it, the draft's text replaced with the notes of 1.2.1 and 1.2.0 (1.2.0 was never published) and the files, SHA-256s and checks, and it was published. The tag `v1.2.0` stays local and unpublished. **Not done:** the installers were not installed or started on another computer; the hub's catalog is updated by the owner with `Update OpenStage Catalog.bat`.

Its build: v1.2.1 (2026-12-09). It carries the Make > Facilitator guide screen and the workbook as a PDF (`bd932d8`), the front pages in the PDF, the web page and a printed copy (`caf53bf`), authors and the kind of copyright on the front pages with the Creative Commons badges, and the bar without its Make workbook button (`a3d4f43`), and the window opening the Creative Commons pages those choices link to (`72204e1`); the notes are `docs/release-notes/1.2.1.md`. The lightweight tag `v1.2.1` points at `72204e1`. It was first made on the label commit `5b77d84`, and a build ran from that (08:43) before the window's link fix was added; the tag, never pushed, was moved to `72204e1` with the owner's yes, and that first setup is kept aside as `.earlier-20261209-090136`, never published. `v1.2.0` (`3a9dc6b`) was built on 2026-12-08 and is superseded by 1.2.1 without being published. Checked on `a3d4f43`: 2,294 automatic tests (2,289 pass; five skipped, all opt-in validators), the seven browser checks headless (program 215, editor 289, design 42, sessions 30, project 29, settings 7, closing 6; all pass); on `72204e1`: `cargo test` of the window (5 pass). **Windows:** built from a clean checkout of the tag (the worktree `OpenStageGuide-release-build` at `72204e1`, detached at `v1.2.1`, nothing uncommitted) by `BUILD SIGNED GUIDE RELEASE.bat`: kept as `.local/release-v1.2.1/OpenStage-Guide-1.2.1-Setup.exe`, 31,379,232 bytes, SHA-256 `0d1228bcce153c3ae4d692cf89ff456b791c6b8eb3b6cff71e7c9f80933cc35b` (the `.sha256.txt` beside it agrees), signed by Jason Wrench (valid) and timestamped by Microsoft's time stamping authority. `build_installer.py --check` on it: 7 of our files signed by Jason Wrench (the setup, the window, the uninstaller and four installer plugins); Node keeps the OpenJS Foundation's signature and the WebView2 bootstrapper Microsoft's. The window's log is `%TEMP%\guide-release-20261209-090136.log`. **Not done:** the setup was not installed or started by Claude; the tag is not pushed, so the Mac workflow has not run; no GitHub release; the hub's catalog is updated by the owner with `Update OpenStage Catalog.bat`.

**Published: v1.1.0** (2026-12-06, a plain release, the latest until 1.2.1, with `OpenStage-Guide-1.1.0-Setup.exe` and its `.sha256.txt` beside the signed Mac version, `OpenStage-Guide-1.1.0-mac-apple-silicon.dmg` and its `.sha256`; `.local/release-v1.1.0/RELEASE-NOTES.md` is the notes page with the files, the SHA-256 and what was checked added; the setup downloaded again without signing in has the same size, the same SHA-256 and a valid, timestamped signature by Jason Wrench). It carries `075e21c` (the Save window for every file the program makes, File > Where files are saved, the Export list under Make the workbook, the title and copyright pages, and the certificate of completion form); the notes are `docs/release-notes/1.1.0.md`. The release label is on `9fe5541`, which the lightweight tag `v1.1.0` points at; `main` and the tag were pushed after the Windows build. Checked on `075e21c`: 2,283 automatic tests (2,278 pass; five skipped, all opt-in validators), the seven browser checks headless (program 201, editor 289, design 42, sessions 30, project 29, settings 7, closing 6; all pass), the Word schema validator on five samples, and the real Windows Save window opened once by the owner. **Windows:** built from a clean checkout of the tag (the worktree `OpenStageGuide-release-build`; `git status --porcelain` nothing after, `git describe --tags --exact-match HEAD` printed `v1.1.0`) by `BUILD SIGNED GUIDE RELEASE.bat` on the Desktop (put back from the `.local` copy): kept as `.local/release-v1.1.0/OpenStage-Guide-1.1.0-Setup.exe`, 31,291,696 bytes, SHA-256 `b03f1122e9b7e8404f427594ea07ee5918798ec8fb6493854076af355ebf5d14` (the `.sha256.txt` beside it agrees), signed by Jason Wrench and timestamped by Microsoft's time stamping authority. `build_installer.py --check` on it: 7 of our files signed by Jason Wrench (the setup, the window, the uninstaller and four installer plugins); Node keeps the OpenJS Foundation's signature and the WebView2 bootstrapper Microsoft's. The window's log is `%TEMP%\guide-release-20261206-171807.log`. **Mac:** the Mac workflow built the tag (run `47710168788`, commit `9fe5541`), signed and notarized it, and its check passed; it left the published release alone, so the .dmg (47,310,287 bytes, SHA-256 `4f0e3ecef6d572fc20ade0787e74cf50b59f8a09b7671dc672b10ebcb45ad490`) was taken with `gh run download` and added by hand. **Not done:** `cargo test --locked` was not run for this release; neither installer was installed or started; the hub's catalog is updated by the owner with `Update OpenStage Catalog.bat`.

**Published: v1.0.3** (2026-12-06, a plain release, the latest, with `OpenStage-Guide-1.0.3-Setup.exe` and its `.sha256.txt`; the notes are
`docs/release-notes/1.0.3.md`, and `.local/release-v1.0.3/RELEASE-NOTES.md` is that page with the files, the SHA-256 and what was checked added; the copy
downloaded again without signing in has the same size, the same SHA-256 and a valid, timestamped signature by Jason Wrench). It carries `b29d17a` (the tools beside the guide stay in place when the content area takes focus)
and `a06eb1e` (the workbook's leak check accepts the author's JPEG and GIF pictures, which the workbook already kept in their own kind), and `fa88a08`
(the Mac workflow gathers the window's resources before its tests). The release label is on `6f2f96d`, which the lightweight tag `v1.0.3` points at;
`main` and the tag were pushed before the build. Checked on the bumped tree before tagging: 2,252 automatic tests (2,247 pass; five skipped, all opt-in
validators) and `cargo test --locked` 5 of 5. **Windows:** built from a clean checkout of the tag (the worktree `OpenStageGuide-release-build`; `git status
--porcelain` nothing before and after, `git describe --tags --exact-match HEAD` printed `v1.0.3`) by `BUILD SIGNED GUIDE RELEASE.bat` on the Desktop (put back
from the `.local` copy, which reads the tags of this folder), which runs `npm ci` there and `python -I tools/build_installer.py --sign`: kept as
`.local/release-v1.0.3/OpenStage-Guide-1.0.3-Setup.exe`, 31,288,008 bytes, SHA-256 `48021898dfbe9fb8d97aa966d619511e8ea73b23af9be7f14efdccb0a1a577ab`
(the `.sha256.txt` beside it agrees), signed by Jason Wrench and timestamped by Microsoft's time stamping authority. `build_installer.py --check` on it: 7 of
our files signed by Jason Wrench (the setup, the window, the uninstaller and four installer plugins); Node keeps the OpenJS Foundation's signature and the
WebView2 bootstrapper Microsoft's. The window's log is `%TEMP%\guide-release-20261206-114756.log`. **Mac:** the Mac workflow started on the tag push (run
`47675202321`, which checked out `6f2f96d`) and was still running when the release was published, which was not held for it because the hub carries
no Mac version yet. Its build job passed: signed with the Developer ID, notarized (`source=Notarized Developer ID`), stapled and validated. Its release
job then stopped as it is meant to, because the release was already published, so the run shows as failed. The .dmg was taken from the run's page,
`OpenStage-Guide-1.0.3-mac-apple-silicon.dmg`, 47,282,383 bytes, SHA-256 `ad550eec18e56e225a12d12d89073958832831bdac2ef88a006006579f80a5a7` (the run's
`.sha256` agrees), and added to the release by hand with its `.sha256`, and the notes updated; the copy downloaded again without signing in has the
same SHA-256. **Not done:** the
setup was not installed or started; the browser check that covers `b29d17a` was not run again for the release. **The hub's catalog (the update feed) is
updated:** a dry run beforehand changed only the Guide, 1.0.2 to 1.0.3; the owner then ran `Update OpenStage Catalog.bat`, and the catalog published at
17:01 UTC (`openstage-catalog.json` on the hub's `catalog` release) points the Guide at the 1.0.3 Windows setup with SHA-256 `48021898...a577ab`. The 1.0.2
release, published with the Mac workflow's draft text as its notes, was given its notes, its files and their SHA-256 on the same day.

**Published: v1.0.2** (2026-12-05, a plain release, the latest, with `OpenStage-Guide-1.0.2-Setup.exe` and its `.sha256.txt` beside the signed Mac version,
`OpenStage-Guide-1.0.2-mac-apple-silicon.dmg`, which the Mac workflow built from the same tag). The release label is on `5d28944`, which the lightweight
tag `v1.0.2` points at (pushed with `main` before the build). Built from a clean checkout of the tag (the worktree `OpenStageGuide-release-build`; `git status
--porcelain` nothing before and after, `git describe --tags --exact-match HEAD` printed `v1.0.2`) by `BUILD SIGNED OPENSTAGE GUIDE RELEASE.bat` on the Desktop
(the `.local` copy with a fetch of the tags added), which runs `npm ci` there and `python -I tools/build_installer.py --sign`: kept as
`.local/release-v1.0.2/OpenStage-Guide-1.0.2-Setup.exe`, 31,284,912 bytes, SHA-256 `d58e554747af8c3d718815ec87e3569f3b3de3dfc356e593eca32587a5e0761e`,
signed by Jason Wrench and timestamped. It carries Node 24.23.0, the Node that built it. The copy uploaded to the draft was downloaded again and has the same
SHA-256. The window's log is `%TEMP%\guide-release-20261205-190212.log`.

**Published: v1.0.1** (2026-12-01, a plain release, the latest, with `OpenStage-Guide-1.0.1-Setup.exe` and its `.sha256.txt`; the notes are `docs/release-notes/1.0.1.md`, and `.local/release-v1.0.1/RELEASE-NOTES.md` is that
page with the files, the SHA-256 and what was checked added; `main` was pushed at `e6527f7` and the lightweight tag `v1.0.1` made on that commit before the build; the tag was pushed after it). It ships `ecf8e39`: an installed window uses only the program
files and the Node its own setup put beside it, which closes the Low finding (G-1) of the security re-review of 1.0.0. Built from a clean checkout of the tag (a worktree of the repository named `OpenStageGuide-release-build`, beside it; `git status --porcelain` nothing
before and after, the tag on HEAD) by `BUILD SIGNED GUIDE RELEASE.bat` (on the Desktop, spare copy in `.local`), which runs `npm ci` there and `python -I tools/build_installer.py --sign`: `OpenStage Guide_1.0.1_x64-setup.exe`, kept as
`.local/release-v1.0.1/OpenStage-Guide-1.0.1-Setup.exe`, 31,070,800 bytes, SHA-256 `a228fc3ae8d1ed297e95e5e65ee2291214530794b8c4af5b9d3f08075b587485`. Its build number, `a3191e3d`, was computed from the unpacked setup's files with
the program's own snapshot function (which gives 54806263 for the 1.0.0 setup); About itself was not looked at. Checked: 2,250 automatic tests on the bumped tree (2,245 pass; five skipped, all opt-in validators), `cargo test --locked`
5 of 5, `cargo check --release --locked` with no warnings; `build_installer.py --check` on the setup (7 of our files signed and timestamped by Jason Wrench: the setup, the window, the uninstaller and four installer plugins; Node keeps
the OpenJS Foundation's signature and the bootstrapper Microsoft's); unpacked with 7-Zip, the 299 program files of `src`, `program` and `public` are identical to the commit, so are the seven scripts, `package.json`, `package-lock.json`,
`LICENSE` and `NOTICE`, and `release.txt` says `v1.0.1`. No file of `src`, `program`, `public` or `scripts` changed since 1.0.0, so the seven browser checks were not run again. **The fix was tried** on the unpacked, signed windows,
started with scratch guides and WebView2 folders, and a decoy program folder named by `OPENSTAGE_GUIDE_APP_ROOT`: 1.0.0 ran the decoy; 1.0.1 ignored it, ran its own files and its server came up; a copy of 1.0.1 with `resources\node` removed
started nothing and logged "the Node carried with the window was not found" (the window shows "OpenStage Guide could not find its own files. Reinstall it."), although a Node was on the path; the name `OPENSTAGE_GUIDE_APP_ROOT` is no
longer in the window program's text (it is in 1.0.0's). The release was downloaded again without signing in: same size, same SHA-256 and a valid, timestamped signature by Jason Wrench; the update check, run on the real list of
releases, tells alpha 8, alpha 11 and 1.0.0 that 1.0.1 is out and 1.0.1 that it is the newest. **Not done:** the setup was not installed (only started from unpacked files; the installed 1.0.0 and the build's bare window were
also started, to look at them); nothing was tried with a screen reader; **the hub's catalog (the update feed) was not updated**: the owner runs `Update OpenStage Catalog.bat` (in the OpenStage Hub folder) after the current builds. Its dry run on 2026-12-01
showed that it also moves OpenStage Author and OpenStage Studio to 1.0.0 (both already published) and this Guide to 1.0.1. One thing to know when looking at this computer from inside a packaged app (one that Windows runs in its own file isolation): its processes see a stale,
copied `%LOCALAPPDATA%\OpenStage Guide` (the 14 November build, kept under `AppData\Local\Packages\<the app's package>\LocalCache`), so the installed program has to be looked at from a process Explorer started.

**Published: v1.0.0** (2026-11-27, a plain release, the latest, with `OpenStage-Guide-1.0.0-Setup.exe` and its `.sha256.txt`, and the release notes kept as `.local/release-v1.0.0/RELEASE-NOTES.md`; `main` was
fast-forwarded to `0d32abf` and pushed with the tag, and the release was downloaded again without signing in: same size, same SHA-256 and a valid, timestamped signature by Jason Wrench; the update check, run on the
real list of releases, tells alpha 8, alpha 10 and alpha 11 that 1.0.0 is out and 1.0.0 that it is the newest.)
(2026-11-27; release label on `c79174d`, which the lightweight tag `v1.0.0` points at and which the build came from, a clean checkout of that tag in a worktree of the
repository, removed afterwards (`git describe --tags --exact-match HEAD` printed the tag and `git status --porcelain` nothing before it was built); the tag is not pushed. `OpenStage Guide_1.0.0_x64-setup.exe`,
31,068,632 bytes, SHA-256 `80e7f787dea5f6b4259dd7f815c3b901a29b949306bfb8fd8c1121c3b98f3351`, About reads version 1.0.0, build `54806263`), built with `python -I tools/build_installer.py --sign`. It is alpha 11 and what
was pushed to `main` after it (`TESTING-TODO.md`, Publishing), released as 1.0 by the owner's decision, with url 2.5.9 and cookie 0.18.3 in the window's lock (the security review's R-N1). **The build script stopped
at its own check:** the setup now carries Microsoft's WebView2 bootstrapper (`embedBootstrapper`), signed by Microsoft, and the script's list of makers' files did not name it, so it was taken for one of ours signed
by someone else. The setup had already been built and signed. The script's own `check_installer` was run on it again with the bootstrapper named as Microsoft's, and passed, and the SHA-256 file was written as the
script writes it; the list is fixed in `694b244`, after the tag, and `build_installer.py --check` with it passes on this setup. Checked: 2,250 automatic tests on the clean checkout (2,245 pass; five skipped, all
opt-in validators), `cargo test --locked` 5 of 5, and the seven browser checks there (193, 29, 289, 42, 7, 6 and 30). Signed and timestamped (7 of our files by Jason Wrench: the setup, the window, the uninstaller
and four installer plugins; Node keeps the OpenJS Foundation's signature and the bootstrapper Microsoft's); `installer.nsi` says `INSTALLWEBVIEW2MODE "embedBootstrapper"` and the setup carries no `NSISdl.dll`.
Unpacked with 7-Zip: the 299 program files of `src`, `program` and `public` are identical to the commit (the four the add-in alone uses are left out on purpose by `prepare.mjs`), so are the seven scripts and
`package.json`, and `release.txt` says `v1.0.0`. The seven browser checks pass on the unpacked files with the setup's own Node (193, 29, 289, 42, 7, 6 and 30), and its signed window, started from the unpacked
folder with its own WebView2 profile and a scratch guides folder and driven through its debug port, showed the program with fifteen menus, its About read "Version 1.0.0, build 54806263.", and when it was closed
the page saved first, the server said `OPENSTAGE_CLOSE_READY` and stopped by itself in 25 ms. The setup is kept as `.local/release-v1.0.0/OpenStage-Guide-1.0.0-Setup.exe` with its `.sha256.txt` (not in the
repository). **Not done:** the setup was not installed; nothing was opened in a real Word or with a screen reader.

**Published: v0.1.0-alpha.11** (2026-11-24, a plain release, the latest, with `OpenStage-Guide-0.1.0-alpha.11-Setup.exe` and its `.sha256.txt`; `main` was fast-forwarded to `375da41` and pushed with the tag, and the release was
downloaded again without signing in: same size, same SHA-256 and a valid, timestamped signature by Jason Wrench; the update check, run on the real list of releases, tells alpha 8 and alpha 10 that alpha 11 is out and alpha 11 that it
is the newest. The seven browser checks were run again on the clean checkout of the tag before it was published: 192, 29, 289, 42, 7, 6 and 30.)
(2026-11-23; release label on `eed6d87`, which the lightweight tag `v0.1.0-alpha.11` points at and which the build came from, on the branch `alpha-11`, a clean checkout of that tag in
a worktree of the repository, removed afterwards (`git describe --tags --exact-match HEAD` printed the tag and `git status --porcelain` nothing before it was built); `OpenStage Guide_0.1.0_x64-setup.exe`, 29,277,224 bytes, SHA-256
`2d3f062a317efc643aac829145c83949fc8d674197dcbc155111e509e3c4dfd3`, About reads build `c979a240`), built with `python -I tools/build_installer.py --sign`. It is alpha 10 and the session work of the product specification of
2026-11-22, all four milestones (`docs/SESSION-MATERIALS-2026-11-23.md`): session templates, the 46 timed activities, phases, the run sheet and the preparation checklist, five layouts of the participant workbook, card decks
and a presentation file, outputs that say when the guide has changed since, bringing changes back from a presentation, and the seam for optional AI help (no model is built in). Checked: 2,226 automatic tests on the clean checkout
(2,221 pass; five skipped, all opt-in validators) and the browser checks (192, 29, 289, 7, 6, 42 and the new sessions check's 30; see above for where they were run). Signed and timestamped (8 of our files by Jason Wrench; Node keeps
its makers' signature), re-checked with `sign_windows.py --check`; unpacked with 7-Zip: the 296 program files of `src`, `program` and `public` are identical to the commit (the four the add-in alone uses, `picker.html` and the PDF
library, are left out on purpose by `prepare.mjs`) and `release.txt` says `v0.1.0-alpha.11`. **Not done for this build:** the browser checks were not run again on the unpacked files with the setup's own Node, and the signed
window was not started from the unpacked setup. The release page says so.

**Published: v0.1.0-alpha.10** (2026-11-16, a plain release; pushed to `main` as 684f99a and tagged at the built commit `ab7fd6b`; downloaded again without signing in, same SHA-256 and a valid, timestamped signature, and the update check, run on the real list of releases, tells alpha 8 and alpha 9 that alpha 10 is out and alpha 10 that it is the newest) (2026-11-16, release label on `ee57aa8`, built from `ab7fd6b` on the branch `release-alpha10`, a clean checkout in a worktree of the repository
made from `main` with the alpha 9 fixes merged in (`3102bda`); `OpenStage Guide_0.1.0_x64-setup.exe`, 29,210,984 bytes, SHA-256 `6c1b60853199fc9ab8aafe7f194847b24904622705442deb350cadd5f408d86f`, About reads
build `4c380b62`), built with `python -I tools/build_installer.py --sign`. It is alpha 9 (below, never published) and what was built on `main` after it: the **design desk** (the Design menu: needs and objectives with Bloom's
verbs, models and activities with their citations and an optional connection to Prism Reference Manager, the course map, the storyboard that makes a new guide or a skeleton for Author or Scroll or item slots for
OpenAssess, and the evaluation plan by Kirkpatrick level as a PrismStatistics file), **Insert > Block...**, **File > Save for PrismStatistics...**, bookmarks in the PDF, and the Author export in Author's published format
(0.49.0). Checked: 2,053 automatic tests (2,050 pass; three skipped: Author's validator twice, while Author's unpublished working copy is ahead of its published format, and Scroll's schema, which is opt-in) and the six
browser checks on the clean checkout (192, 29, 289, 7, 6 and the design desk's 42). Signed and timestamped (8 of our files by Jason Wrench; Node keeps its makers' signature), unpacked: 293 files of the program
identical to the commit, `release.txt` says `v0.1.0-alpha.10`, the six browser checks pass on the unpacked files with the setup's own Node (192, 29, 289, 7, 6, 42), and its signed window, started from the unpacked
folder and driven through its debug port, answered with version 0.1.0 and build `4c380b62`, had fifteen menus and opened the design desk, made a tagged PDF with bookmarks with the setup's own Node and Edge, and closed in
2.0 seconds with a change not yet saved, saving it first. Not opened in a real Word, not run against the real Prism Reference Manager, PrismStatistics, OpenAssess, Author or Scroll. Not installed by the author. The release notes are in the release notes folder.

**Alpha 9 (built and signed, never published; superseded by alpha 10, which holds everything in it):** (2026-11-16, release label on 7b08e59, built from 0a98a77 on the branch `alpha9-fixes`, a clean checkout in a worktree of the repository so that no other session's
uncommitted work got in; `OpenStage Guide_0.1.0_x64-setup.exe`, 29,172,336 bytes, SHA-256
`d3f4f6e99668cb5abe212b634873346984d524bf5b301ef6b2f67825e9ccba03`, About reads build `e8023e92`), built with `python -I tools/build_installer.py --sign`. It is alpha 8 and the seven pieces built after it:
**File > Save as PDF...** (a tagged PDF made by Edge on this computer), **Bullets**, **moving a whole module or lesson** (drag, Alt+Shift+Up or Down, Edit menu), **pictures inside table cells**,
**copying a picture between guides**, and the Layout tool's **icon column** and **slide picture beside the script** (tables in the Word file only); and the fixes for what the Guide book found in alpha 7:
a block, form or table added from a lesson's Time line or a fact goes after the last fact; the Review notes an Expected answer with no Ask; a planning form ticks and dims the facilitator-only box;
the Glossary and References headings and the licence page reach the participant workbook; the Materials list files a facilitator-only form under The facilitator; Ctrl+P prints; the tools and About speak
of the guide, not of a document or the Word add-in. Before the first build the browser checks found a lost update in the Layout tool (fixed in 0750e48, with a test that fails without the fix) and two timing
races in the checks themselves. The first build of this alpha (sha `7ce745cd`, build `df04cfed`) was set aside and rebuilt after the Guide book fixes. Checked: 1,969 automatic tests (one opt-in skipped) and
the five browser checks on the clean checkout (186, 29, 278, 7, 6). Signed and timestamped (8 of our files by Jason Wrench; Node keeps its makers' signature), unpacked: 274 files of the program identical to
the commit, `release.txt` says `v0.1.0-alpha.9`, the five browser checks pass on the unpacked files with the setup's own Node (186, 29, 278, 7, 6), and the Word files the program makes pass the Word schema
validator (icon column included). Its signed window, started from the unpacked folder and driven through its debug port, answered with version 0.1.0 and build `e8023e92`, had the new menu items, made a tagged
PDF with the setup's own Node and Edge, moved a module with Edit > Move module or lesson down and took it back with one Ctrl+Z, moved one by dragging its heading (the mouse movement was sent by a test
program, not a hand), put a form in from a lesson's Time line after the lesson's fact, and closed in 1.3 seconds with a change not yet saved, saving it first. Not opened in a real Word: the layout, bullet and
cell-picture files. Not pushed, not published, not installed by the author.

**Latest published: v0.1.0-alpha.8**, published as a release (not marked pre-release; tag on b89c28f; on GitHub `OpenStage-Guide-0.1.0-alpha.8-Setup.exe`, the same bytes) (2026-11-15, release label on b89c28f; `OpenStage Guide_0.1.0_x64-setup.exe`, 29,170,672 bytes, SHA-256
`189f62accb4e9ba8a831fd1eb6b33a2daf7732931d072eefb2bf5be26431c71f`, About reads build `5105a1e7`), built with `python -I tools/build_installer.py --sign`. It is alpha 7
and one change: **Clear previous guides** on the home screen leaves the guides off the list (a time is kept as a setting; no guide file is deleted, moved or changed), a
button brings them back, and Open guide still lists every guide. Signed and timestamped as below (8 of our files by Jason Wrench; Node keeps its makers' signature), unpacked:
272 files of the program identical to the commit, `release.txt` says `v0.1.0-alpha.8`, the five browser checks pass on the unpacked files with the setup's own Node (173, 29,
234, 7, 6), and its signed window, started from the unpacked folder, answered with version 0.1.0 and build `5105a1e7` and its home screen had the new button (not pressed:
it would have written a setting in the author's folder). Downloaded again from GitHub without signing in, the file has the same hash and a valid, timestamped signature, and a copy that says it is alpha 7 asked Check for updates and was told alpha 8 is out. Not yet installed by the author.

**v0.1.0-alpha.7**, published the same day as a pre-release (tag on 3baba18; on GitHub `OpenStage-Guide-0.1.0-alpha.7-Setup.exe`, the same bytes) (release label on 3baba18; `OpenStage Guide_0.1.0_x64-setup.exe`, 29,168,344 bytes, SHA-256
`3fc537c56221da757d90c284e4c8d747b99d57293812b0c23e733951ffe4a8a0`, About reads build `0bd2e09a`), built with `python -I tools/build_installer.py --sign`. It holds alpha 6's
fixes (menus stay inside the window, one name per tool) and the whole kit written on 2026-11-15 (lesson details, a wider time model, script mechanics, reference pages, the
planning kit and Materials list, the Layout tool and one-page summary, import of a Word file and pasted text, Save as web page, Print, table columns and joined cells,
table titles, picture details; see `docs/KIT-SPEC-2026-11-15.md`). Signed and timestamped as below (8 of our files by Jason Wrench; Node keeps its makers' signature),
unpacked: 272 files of the program identical to the commit, `release.txt` says `v0.1.0-alpha.7`, the five browser checks pass on the unpacked files with the setup's own
Node (162, 29, 234, 7, 6), and its signed window, started from the unpacked folder, answered with version 0.1.0 and build `0bd2e09a` and its menus held the new File
and Make items. Downloaded again from GitHub without signing in, the file has the same hash and a valid, timestamped signature, and a copy that says it is alpha 5 asked Check for updates and was told alpha 7 is out (a copy that says alpha 7 was told it is the newest). Not yet installed or seen by the author. Alpha 6 (built and signed, `installers-signed-2026-11-14-alpha6`) is skipped: it will not be published.

**v0.1.0-alpha.5**, published the same day as a pre-release (tag on 8bd69c8; on GitHub `OpenStage-Guide-0.1.0-alpha.5-Setup.exe`, 29,099,424 bytes,
SHA-256 `68fa136c63bec5883f13bfda14b10bf9811631d094b1aaae7bb9925b7bcbd028`, About reads build `b1b05fdd`), built with `python -I tools/build_installer.py --sign`. It adds
only the new wording of the Accessibility screen (the Word check is advised for a Word file saved from the guide; Go there says "in the guide"). Signed and timestamped as below
(8 of our files by Jason Wrench; Node keeps its makers' signature), unpacked: 259 files of the program identical to the commit, `release.txt` says `v0.1.0-alpha.5`, the five
browser checks pass on the unpacked files with the setup's own Node (112, 29, 217, 7, 6), and its signed window, started from the unpacked folder, showed the fourteen menus
on one row at 1360 by 900. Downloaded again from GitHub without signing in, the file has the same hash and a valid signature, and a copy that says it is alpha 4 asked
Check for updates and was told alpha 5 is out. Not yet seen installed by the author.

**v0.1.0-alpha.4**, published the same day as a pre-release (tag on 8af0500; on GitHub `OpenStage-Guide-0.1.0-alpha.4-Setup.exe`, 29,092,600 bytes,
SHA-256 `b174758911e0395313f37e1678c476a113fd0b61c1571f0798cbaeaf1f36f236`, About reads build `e27dca16`), built with `python -I tools/build_installer.py --sign`. It adds
the fourteen menus (Start, Sections, Activities, Slides, Assessment, eLearning, Check & Plan, Make between View and Help; `PROGRAM_MENUS` in `src/guide-tools.mjs`), the four
tools only the program has (Add Lesson, Learning Outcomes, E-Learning Cues, Accessibility) and the blocks' icons drawn on the guide's page. Signed and timestamped as below
(8 of our files by Jason Wrench; Node keeps its makers' signature), unpacked: 259 files of the program identical to the commit, `release.txt` says `v0.1.0-alpha.4`, the five
browser checks pass on the unpacked files with the setup's own Node (112, 29, 217, 7, 6), and its signed window, started from the unpacked folder, showed the fourteen menus
on one row at 1360 by 900 with the icons on the page. Downloaded again from GitHub without signing in, the file has the same hash and a valid signature, and a copy
that says it is alpha 3 asked Check for updates and was told alpha 4 is out. Not yet seen installed by the author.

**v0.1.0-alpha.3**, published the same day as a pre-release (tag on 7120c09; on GitHub `OpenStage-Guide-0.1.0-alpha.3-Setup.exe`, 29,088,176 bytes,
SHA-256 `e59eda6e05d07c7625c37087ef31ca87de2bd27734778a97cc483f72e366ff2f`), built with `python -I tools/build_installer.py --sign`. It adds zoom for the guide's page (View menu,
the formatting bar, Ctrl+Alt+= - 0, Ctrl and the wheel over the guide) and the fix for the empty space below a long guide. Signed and timestamped as below (8 of our files by
Jason Wrench; Node keeps its makers' signature), unpacked: 259 files of the program identical to the commit, `release.txt` says `v0.1.0-alpha.3`, and the server in its own
files, with its own Node, answered, kept a setting and told the window the page had saved. Downloaded again from GitHub without signing in, the file has the same hash and a
valid signature, and copies of alpha 1 and 2 asked Check for updates and were told alpha 3 is out. Not yet seen installed by the author.

**v0.1.0-alpha.2**, published the same day as a pre-release (tag on 8463662; on GitHub `OpenStage-Guide-0.1.0-alpha.2-Setup.exe`, 29,093,272 bytes,
SHA-256 `0ce8a60f71db498246ca5ee782fc46babe96f684ad35944552b19d7441dc2e3b`), built with `python -I tools/build_installer.py --sign`. It adds what the
program remembers in a file beside the guides, one guides folder for the window and the browser, saving before the window closes, and no "prototype"
in what the program shows. Signed and timestamped as below (8 of our files by Jason Wrench; Node keeps its makers' signature), unpacked: 258 files of
the program identical to the commit, `release.txt` says `v0.1.0-alpha.2`, and the server in its own files, with its own Node, answered, kept a setting and told the
window the page had saved. Downloaded again from GitHub without signing in, the file has the same hash and a valid signature, and a copy of alpha 1
asked Check for updates and was told alpha 2 is out. Not yet installed or opened by anyone.

The first signed setup, v0.1.0-alpha.1:

The signed setup is built: `python -I tools/build_installer.py --sign`, from commit 80a6eda, release `v0.1.0-alpha.1` (recorded in `release.txt` for Check
for updates). `OpenStage Guide_0.1.0_x64-setup.exe`, 29,100,176 bytes, SHA-256
`021df4a19d5171bf334ad9b8eca11b30919f993ead07ea2f3f200cb57ab9009b`. The setup and every program of ours in it (the window, the uninstaller and the five
installer plugins) are signed by Jason Wrench and timestamped; the Node that runs the server keeps the OpenJS Foundation's valid signature; the program
holds no folder name of the computer that built it. Its uninstaller deletes only the files the setup put in the install folder, and never the guides in
`Documents\OpenStage Guides`. This setup was published on 2026-11-14 as the pre-release v0.1.0-alpha.1 (on GitHub the file is named
`OpenStage-Guide-0.1.0-alpha.1-Setup.exe`, the same bytes) and was installed and opened by the author.

The setup built from a08348d (SHA-256 `263e8c60...7bc0`) is superseded and must not be used: its file list left out `scripts/updates.mjs`, which the server
loads, so an installed copy would not have started. 80a6eda adds it, and `tests/shell-prepare.test.mjs` fails if the server ever loads a script, source folder
or package that `prepare.mjs` does not carry. The new setup was unpacked and the server in its own files was started with its own Node: `/health`, the
program page, the tools pane and `/api/updates` answered, and the add-in's file window and PDF library were not there.

Earlier (2026-11-13), built and tried by script on the author's computer: the window starts the carried Node, the server says where it is, the page
answers, and the server stops when the window is killed.
