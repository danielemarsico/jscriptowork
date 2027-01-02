# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and versions follow [semver](https://semver.org/) as `vMAJOR.MINOR.PATCH` git
tags. Releasing means promoting `Unreleased` to a `## [X.Y.Z] - YYYY-MM-DD`
heading and pushing the matching tag; `.github/workflows/release.yml` then
builds, tests, and publishes a zip (library and compiled examples),
`launcher.min.js` and `launcher.js` as release assets, using that section as the release notes. The
undated sections below predate the first tagged release and are reconstructed
from the git history.

## [Unreleased]

### Fixed

- `examples/share-folder.js`: uploads taking longer than about 30 seconds failed
  with "The operation timed out". The time limits are now much longer, and a
  failed upload says how long it took and how to check whether the site is up.

## [1.2.0] - 2026-12-31

### Added

- `examples/share-folder.js` can encrypt the zip with a password (AES-256, by
  Windows' own `tar.exe`). The password is hidden while typed, and nothing is
  uploaded unless every file with contents is encrypted. File names stay
  readable, and opening the zip takes 7-Zip or similar.

### Fixed

- `read_binary_file()` and binary HTTP responses (`http_request_bytes()`) failed
  with "VBArray expected" on Windows versions before 11 24H2 / Server 2025. CI
  now also runs the suites on Windows Server 2022, which has the older engine.
- `examples/share-folder.js`: a folder directly under a drive (`C:\folder`)
  passed `"C:\"` to `tar.exe`, whose closing quote was lost.

## [1.1.0] - 2026-12-31

### Added

- `test-windows.bat` — double-click to run every suite (window and network tests
  included), the minified bundle if present, and the examples on a Windows PC.
  Works on a temporary copy and writes `test-results-windows.txt`.

### Changed

- `examples/share-folder.js` uploads to Litterbox (`litterbox.catbox.moe`)
  instead of `0x0.st`, which no longer accepts uploads. Links now last 72 hours;
  set `EXPIRES_IN` to `1h`, `12h` or `24h` for less.

## [1.0.0] - 2026-12-31

First tagged release. Download `jscriptowork-v1.0.0.zip` for the library and
ready-to-run examples, `launcher.min.js` for the library alone, or `launcher.js`
for the same library in readable form.

### Fixed

- `docs/index.html`: the quick-start sample called `http_get()`, which does not
  exist; the unfinished Ko-fi button was visible despite its `hidden` attribute;
  `qrcode.js` was missing from the library table; sections had no space between
  them.
- The minified bundle was broken under JScript: `flat()` returned wrong results
  and minitest reported "0 / 0" tests. `tools/minify.mjs` now sets terser's
  `ie8` option, and CI and the release job also run `test-polyfills.js` through
  the minified bundle.
- `parse_date` (`libs/system.js`) returned wrong dates for days and months `08`
  and `09` (read as octal), and for some dates when run at the end of a month.
- A test run that records no tests at all now prints `NO TESTS RAN` and exits
  with 1 instead of counting as a success. `_test.exit_code(counts)` is new.
- CI was red on `main` from two pre-existing test problems, now fixed:
  - Three stray `bin/mydata-*.txt` report files had been committed by
    accident, so `test-helpers.js`'s `write_report_to_file` test found four
    matching files where it expected the one it just wrote. Removed them,
    gitignored the pattern, and the test now clears any stale report first so
    it can't be tripped by leftovers again.
  - `test-win.js`'s `kill_process` test slept a fixed 700 ms for a spawned
    `ping.exe` to appear, which was too short on a busy runner - it failed
    intermittently and left the ping orphaned. It now polls for the process to
    appear and to disappear instead of sleeping a fixed interval.

### Added

- Releases now include a zip with the minified launcher and every example,
  compiled, minified and with a `.bat` to double-click
  (`tools/package-release.mjs`). The release workflow can also be started by hand
  as a dry run that publishes nothing.
- minimist's licence notice, in `libs/minimist.js`, `LICENSE` and the bundles.
- `tools/test-wine.sh` — runs the test suites on Linux with Microsoft's
  `cscript.exe` under Wine.
- `bin/tests/test-office.js` — an **opt-in** suite for the Office COM wrappers
  (`do_in_excel`, `do_in_word`, `do_in_access`), which until now were only
  checked for existence. Everything skips unless `JSW_TEST_OFFICE=1` is set,
  so `run-tests.bat` and CI can run the file unconditionally; with it set,
  each application is probed independently, so a machine with Excel but no
  Access still gets coverage. Each wrapper is checked for handing the
  callback a live COM object, for work inside the callback really reaching
  disk, for quitting the application afterwards, and for surviving a callback
  that throws — which pins today's behaviour, where the exception is
  swallowed and logged rather than propagated.
- `studies/` — findings notes and runnable spikes that are not shipped
  features. First entry: `base64-payload.md`, on distributing the bundle as a
  base64 payload, with `make-base64-bundle.js` as a working proof of concept
  (it runs the test suite and the examples from a base64 payload). The
  conclusion is not to productise it: base64 is a flat ~41% size tax, `eval`
  of one giant string collapses every error onto one line, and it hides
  nothing — while `--compile` already ships one file and the minifier already
  halves it.
- `examples/share-folder.js` — zip a folder, upload it to an anonymous host,
  and show the resulting link as a QR code. Zipping uses `tar.exe` (built into
  Windows 10 1803+) through `exec_command()`; the upload is a real
  `multipart/form-data` POST whose body is assembled in `ADODB.Stream`,
  because raw file bytes cannot survive a JScript string; the QR code is
  generated locally. The example is loud about what the upload means — the
  file becomes public, has no password, and expires on its own — and asks for
  an explicit `yes` before sending anything. Needs Windows 10+, the network
  and a desktop, so it stays example-only with no test suite.
- `libs/qrcode.js` — QR code generation from scratch, with no network and no
  dependencies. `qr_encode(text, options)` implements ISO/IEC 18004: versions
  1-40, error correction L/M/Q/H, numeric / alphanumeric / byte (UTF-8) modes,
  Reed-Solomon over GF(256), all eight mask patterns with the spec's penalty
  scoring, and BCH-encoded format and version information. Renderers come with
  it: `qr_to_ascii` for the console, `qr_to_html` (a `<table>` of coloured
  cells, which the old IE engine behind an HTA draws reliably), `qr_to_svg`,
  and `qr_to_matrix` if you would rather draw it yourself. Total codeword
  capacity is derived from each version's function-pattern layout instead of
  tabulated, so there is one less table to get wrong.
  `examples/qr-code-generator.js` no longer fetches its image from
  api.qrserver.com — it encodes locally and works with the network unplugged.
  `bin/tests/test-qrcode.js` covers the field arithmetic, the published
  generator polynomials, capacity, mode detection, masking, the renderers, and
  two golden symbols module-for-module.
- `build.js --compile <script.js>` — compiles one script into a single
  standalone `.js` that runs as `cscript.exe myscript.bundled.js` with no
  `libs/` folder and no launcher. It scans the script for `load("...")` calls
  and inlines exactly those libs, in `libNames` order rather than the order the
  script asked (`core` has to precede `polyfills`, `console` has to precede
  `log`); a `load()` with a computed argument, or `--all-libs`, inlines
  everything, and a `load()` naming a lib that does not exist fails the compile
  instead of producing a bundle with a hole in it. `--out <path>` chooses the
  output, which defaults to `<script>.bundled.js`. The HTA lib payload is
  emitted only when `ui` is inlined. `dist/` and `--compile` now share the same
  emitters, so the two outputs cannot drift apart — the `dist/launcher.js` this
  produces is byte-identical to the previous build. One behavioural difference
  worth knowing: running through `bin\launcher.js`, the launcher owns
  `WScript.Arguments(0)` and a script's own arguments start at 1; in a compiled
  bundle they start at 0. The compiled file's header says so.
  `bin/tests/test-build.js` compiles a fixture, inspects what got inlined, and
  runs the result as a subprocess.
- A release process. Versions are `vMAJOR.MINOR.PATCH` tags;
  `.github/workflows/release.yml` fires on a `v*` tag push and, on a
  `windows-latest` runner, runs the full test suite, rebuilds `dist/`, minifies
  it, smoke-tests both bundles under `cscript.exe`, and publishes a GitHub
  Release carrying `launcher.js`, `launcher.min.js` and `launcher.bat`.
  Release notes come from the CHANGELOG section for that version, extracted by
  `tools/changelog-notes.mjs` — which fails the release if the section is
  missing or empty, so a tag can't ship without its changelog entry. The
  release uses the runner's built-in `gh` CLI rather than a third-party action.
- `tools/minify.mjs` — an **optional, maintainer-only** minifier for the built
  bundle: `node tools/minify.mjs` turns `dist/launcher.js` into
  `dist/launcher.min.js` at roughly half the size. It is the only part of the
  project that touches Node.js/npm, it runs at build time only, and its output
  is still plain JScript — running jscriptowork continues to need nothing but
  Windows. `build.js` under `cscript.exe` remains the canonical bundler and
  `build.bat` never calls the minifier. Terser is pinned to ES5 output with
  top-level mangling off (the bundle's globals *are* its API, and user scripts
  are `eval`'d against them) and property rewriting off (ES5 allows reserved
  words as property names; ES3 does not). The tool refuses to write a bundle
  that lost a public top-level name or that no longer parses as ES5, and a new
  `minified` CI job runs a suite and an example through the minified bundle on
  `windows-latest`, since only `cscript.exe` can prove JScript accepts it.
  `dist/launcher.min.js` is gitignored — `build.js` recreates `dist/` from
  scratch on every run.
- `docs/index.html` — a hand-written landing page for GitHub Pages. One file:
  every rule of CSS is inline, there are no fonts, CDNs or scripts, and the
  favicon is a `data:` URI, so the page renders with the network blocked and
  can't be broken by a third-party outage. Hero, "what it is", quick start, the
  library table, the can't-be-polyfilled table, and links to the README,
  CHANGELOG, latest release and repo. Responsive, and light/dark through
  `prefers-color-scheme`. GitHub Pages serves it from `main` / `/docs`, so a
  push that changes `docs/` republishes it. The Ko-fi link is present but
  `hidden` until the repo owner supplies a handle.
- `libs/console.js` — the `console` shim, split out of `polyfills.js` so it can
  be loaded on its own (`load("console")`). It now writes through `log()` when
  one exists, falling back to `WScript.Echo`, which makes it work inside an HTA
  too and makes it honour `libs/log.js` levels; `console.debug` was added
  alongside log/info/warn/error. `polyfills.js` is now purely a language-level
  compatibility layer. **Scripts that relied on `load("polyfills")` alone for
  `console` need to add `load("console")`** — the bundled `dist/launcher.js`
  includes every lib, so nothing changes there.
  Its tests moved from `test-polyfills.js` into `bin/tests/test-console.js`.
- `libs/csv.js` — `csv_parse`/`csv_format` and `read_csv_file`/`write_csv_file`.
  RFC 4180 quoting (embedded delimiters, quotes and newlines all round-trip),
  CRLF/LF/CR line endings, BOM stripping, a `headers` option that maps rows to
  objects both ways, plus `delimiter`, `trim`, `eol` and `quote_all`. Tabular
  data no longer needs Excel and a COM server. `bin/tests/test-csv.js`.
- `libs/log.js` — levels for `log()`: `log_debug`/`log_info`/`log_warn`/
  `log_error`, `set_log_level()` (filtering, by name or number), `log_to_file()`
  (tee every line to a file), `set_log_timestamps()`, and `set_log_sink()` for
  routing output elsewhere. Loading it replaces the launcher's `log()`, which
  keeps working unchanged: it logs at INFO with no prefix, so existing output is
  byte-identical until a caller changes the level. `bin/tests/test-log.js`.
- `libs/win.js` — Windows registry and process helpers: `reg_read` (with an
  optional fallback instead of throwing), `reg_write`, `reg_delete`,
  `reg_exists`; `run_command` (exit code) and `exec_command` (captured stdout,
  stderr and exit code); `list_processes`/`process_exists`/`kill_process` over
  WMI; `env` and `expand_env`. `exec_command` redirects to temp files rather
  than reading `shell.Exec()`'s pipes, which deadlock as soon as a child fills a
  pipe buffer. `bin/tests/test-win.js`.
- Asynchronous and binary HTTP in `libs/system.js`:
  - `http_request_async(url, method, callback, options)` sends the request and
    returns a handle immediately, so several requests can be in flight at once;
    `handle.wait([seconds])` blocks until the response arrives and fires the
    callback, `handle.abort()` gives up, and `http_wait_all(handles, seconds)`
    resolves a batch. Total cost becomes the slowest request rather than the sum.
  - `http_request_bytes()` hands the response to the callback as a byte array,
    and `http_download_file()` streams a response straight to disk without ever
    materialising it in JScript (and writes nothing unless the status is 2xx).
  - `sleep(ms)` — a guarded `WScript.Sleep` wrapper, since WSH has no
    `setTimeout`.
- `open_hta()` can stream progress back to CScript while the window is open:
  the HTA calls `jsw_progress(value)` and CScript receives each value through
  `options.onProgress`, tunable with `poll_ms`/`max_wait`. With progress
  enabled the window is launched detached and CScript polls a temp file the HTA
  appends to, instead of parking inside `shell.Run` until the window closes;
  `jsw_return`/`onClose` still deliver the final value. `bin/tests/test-ui.js`
  gained end-to-end progress tests plus parsing tests that need no desktop.
- `examples/csv-report.js`, `examples/progress-window.js` and
  `examples/system-info.js`, and a table of every example in the README.

- `CLAUDE.md` — working notes for agents: the `load()`/`eval` scoping rules,
  JScript syntax constraints, testing and build instructions.
- `TODO.md` — known bugs, gaps, and planned work.
- `CHANGELOG.md` — this file.
- `libs/minitest.js`: `skip(name, reason)` / `_test.skip()` for tests that are
  blocked on a known bug or on an unavailable resource (Office, network,
  desktop). Skipped tests are counted separately in the summary and never fail
  the run.
- New test suites:
  - `bin/tests/test-core.js` — Array/String polyfills, `JSON.stringify`,
    `JSON.parse`, `Date.prototype.toJSON`, `Ext.encode` / `Ext.decode`.
  - `bin/tests/test-minitest.js` — the assertion helpers and the runner itself.
  - `bin/tests/test-minimist.js` — long options, `=` form, `--no-` form,
    booleans, strings, aliases, defaults, `--` separator, `stopEarly`.
  - `bin/tests/test-system.js` — `format_date`, `parse_date`, `randomString`,
    `load_properties`, `save_working_directory` / `load_working_directory`,
    `read`/`write` surface checks.
  - `bin/tests/test-helpers.js` — `read_choice_from_input`,
    `read_date_from_input`, `select_file_from_folder`,
    `select_files_from_folder`, `fill_sheet`, `read_sheet_data`,
    `execute_query`, `get_current_date_as_excel_text`, using stubbed stdin and
    mock Excel/Access COM objects.
- `bin/tests/test-crypto.js` gained SHA-256 message-padding boundary vectors
  (55/56/57/63/64/65/1000 bytes), UTF-8 encoding vectors (2-, 3- and 4-byte
  characters), byte-array vectors (`0xFF`, all 256 byte values), RFC 4231 test
  case 1, and HMAC key-length vectors covering the 64-byte block-size boundary
  and the oversized-key hashing path.
- `bin/tests/run-tests.bat` now runs every suite, grouped by what each one
  requires (offline / disk / network / desktop).
- `examples/json-encode-decode.js` — `JSON.stringify`/`JSON.parse` round-trip
  on a local object, plus a real `http_request` GET against
  jsonplaceholder.typicode.com (a free public API meant for exactly this kind
  of example) parsed with `JSON.parse`.
- `libs/base64.js` — `base64_encode`/`base64_decode` (UTF-8 strings) and
  `base64_encode_bytes`/`base64_decode_bytes` (byte arrays, matching the
  `write_binary_file`/`read_binary_file` convention). JScript has no native
  `btoa`/`atob`. Added `"base64"` to `libNames` in `build.js`.
  `bin/tests/test-base64.js` covers the RFC 4648 known-answer vectors plus
  UTF-8/surrogate-pair round-trips.
- `examples/base64-encode-decode.js` — encode/decode a string and round-trip
  a file's contents through `libs/base64.js`.
- `examples/qr-code-generator.js` — prompts for a URL, then displays a QR
  code for it in a native window via `open_hta()`. The image itself is
  rendered by the HTA's own IE engine fetching an `<img>` from
  api.qrserver.com (goqr.me's free, no-signup QR code API), so no image
  bytes are ever handled in JScript.
- `.github/workflows/tests.yml` — CI on a `windows-latest` GitHub Actions
  runner (the only kind with `cscript.exe`). Runs `bin\tests\run-tests.bat`
  and fails the job on a non-zero exit code, then rebuilds `dist/` and
  `git diff --exit-code`s it to catch a `dist/` that was committed without
  rebuilding from `libs/`.
- `libs/minitest.js`: `_test.summary({ exit: true })` now calls
  `WScript.Quit(1)` if any test in the suite failed (`WScript.Quit(0)`
  otherwise), so a runner can detect failure from the process exit code.
  Off by default (`_test.summary()` with no argument keeps the old
  print-only behaviour) so it does not tear down a host that expects to
  keep going after summary() returns. Every suite in `bin/tests/` now calls
  the `{ exit: true }` form.
- `bin/tests/run-tests.bat` now tracks each suite's exit code and exits
  non-zero itself if any suite failed. When `CI=true` (set automatically by
  GitHub Actions) it also skips the interactive `test-ui.js` suite and the
  final `pause`.
- `libs/crypto.js`: `hmac_sha256_bytes(keyBytes, msgBytes)` — HMAC-SHA-256
  over raw byte arrays, for keys/messages that are not valid UTF-8 strings
  on their own (bytes `>= 0x80` used alone, e.g. a raw `0xaa` byte). Also
  used internally by `hmac_sha256`, which is now a thin UTF-8-encoding
  wrapper around it. `bin/tests/test-crypto.js` gained RFC 4231 test cases
  3, 4, 6 and 7 (previously blocked/skipped, since those vectors use raw
  `0xaa`/`0xcd`/`0xdd` key/data bytes) plus structural coverage for the new
  function.
- `bin/tests/test-http.js` gained an offline stub mode: set
  `JSW_TEST_HTTP_OFFLINE=1` (or run with `CI=true`) to swap `http_request`
  for a local fake that reproduces httpbin.org's responses for exactly the
  requests this suite makes, so the whole file runs with no network access
  and is immune to httpbin.org rate-limiting/downtime.
- `bin/tests/test-build.js` — verifies `build.js`'s output by running
  `cscript.exe build.js` as a real subprocess and checking the regenerated
  `dist/launcher.js`: every lib in `libNames` is inlined (marker comment
  *and* actual source), `load()` is stubbed to a no-op, and
  `_jsw_hta_inline_libs` round-trips (via `eval`) back to the exact
  concatenated source of the `htaLibNames` libs. `libNames`/`htaLibNames`
  are read out of `build.js`'s own source, so the suite tracks that list
  automatically.

### Fixed

- `build.js` stamped `// Generated: <date time>` into the header of
  `dist/launcher.js`, which made the build non-reproducible: the CI step that
  rebuilds `dist/` and runs `git diff --exit-code -- dist/` failed on every run
  — the only difference being the clock reading — regardless of whether `dist/`
  was actually stale. It also meant simply running the test suite (which
  rebuilds `dist/` via `test-build.js`) dirtied the working tree. Replaced with
  a fixed provenance line, so `dist/launcher.js` is now byte-for-byte
  reproducible from the contents of `libs/` alone.
  `bin/tests/test-build.js` gained a regression guard: it runs the build a
  second time and asserts byte-identical output, and asserts the header carries
  no timestamp.
- `parse_date` (`libs/system.js`) read `d.substring(...)` before `d` was
  assigned and ignored its own `ds` parameter, so every call threw
  `TypeError: 'd' is undefined`. Now uses `ds` for the substrings, declares `d`
  first, and falls back to returning the input string for an unrecognized
  format.
- `minimist` short options (`libs/minimist.js`) were unusable: `arg.slice(-1)[0]`
  relies on string bracket indexing, which JScript 5.8 does not support, so
  `key` was always `undefined`. Changed to `arg.charAt(arg.length - 1)`; `-f
  value`, `-v`, `-abc` clustering, `-n5`, `-x=1`, and short-flag aliasing all
  work now.
- `read_sheet_data` (`libs/helpers.js`) branched on `typeof value == "date"`,
  which is never true (`typeof` a `Date` is `"object"`), so date cells fell
  through to `value.trim()` and threw. Now checks `value instanceof Date`.
- `read_sheet_data` threw on a numeric cell in the first column under
  auto-detected column count: the end-of-rows check called `v.trim()` before
  any type conversion. Now converts with `String(v)` first.
- `read_sheet_data` threw on a boolean cell, since booleans matched none of the
  `typeof` branches and fell through to `value.trim()`. Added a `String(value)`
  fallback for any unhandled type.
- `read_date_from_input` (`libs/helpers.js`) matched with an unanchored
  `/\d{8}/`, so `abc20240115` was accepted, `parseInt("abc2")` produced `NaN`,
  and the function returned a (truthy) Invalid Date instead of retrying. The
  pattern is now anchored (`/^\d{8}$/`) and the resulting date is validated
  with `isNaN(d.getTime())` before returning.
- `randomString` (`libs/system.js`) was a `function` declaration inside a lib,
  so it was scoped to `load()` and unreachable from scripts run through
  `bin/launcher.js` (only reachable via the bundled `dist/launcher.js`).
  Converted to `randomString = function(...)` for consistent behaviour.
- `INPUT_FOLDER`, `OUTPUT_FOLDER`, and `DATABASEPATH` are read but never
  defined by either launcher, so `load_working_directory`, `write_report_to_file`,
  and `do_in_access` (without an explicit filename) threw `ReferenceError`
  whenever a caller hadn't defined them. All three now guard the reference with
  `typeof ... !== "undefined"` and fall back to `""`, so they only throw if a
  caller genuinely needs a value neither the global nor an explicit parameter
  supplied.
- `bin/tests/test-crypto.js` had two incorrect expected digests, so the suite
  reported failures against a correct implementation. Both now match the
  published vectors (verified independently):
  `sha256("abc")` is `ba7816bf…f20015ad`, not `ba7816bf…df54f6b8`; RFC 4231 test
  case 2 is `5bdcc146…64ec3843`, not `5bdcc146…64a37827`. No change to
  `libs/crypto.js` was needed.
- `read_all_text_file` in `bin/launcher.js` and `bin/tests/launcher.js` had
  `f.Close()` placed after its `return` statements, so it was dead code and the
  file handle was never released. This intermittently made a later
  `delete_file()` on the same path throw "Permission denied" (reproduced in
  `test-system.js`'s `load_properties` cleanup). Restructured so the handle is
  always closed, and the catch-all error message now includes the path on both
  copies (`bin/launcher.js` previously just said `"file doesn't exist"`, which
  was misleading for other failure causes).
- `stdin`/`stdout` (`libs/system.js`) were declared with `var`, so — like the
  `randomString` bug above — they were scoped to `load()` and not reachable as
  globals under `bin/launcher.js`. Converted to bare assignments.
- `read(n)` (`libs/system.js`) ignored its argument and always read a single
  character (`stdin.Read(1)`). Now reads `stdin.Read(n)`.
- `read_all()` (`libs/system.js`) returned the literal string `"end of stream"`
  at end of stream, indistinguishable from real input. Now returns `""`.
- `list_folders` (`libs/system.js`) enumerated `folder.files`, so it returned
  files, not folders, and assigned its `fso` without `var` (a leaked global).
  Split into `list_files` (the corrected name for the existing files-listing
  behaviour) and a new `list_subfolders` (lists actual subfolders);
  `list_folders` is kept as an alias of `list_files` for backward
  compatibility.
- `load_properties` (`libs/system.js`) dropped any line whose value contained
  `=` (it required exactly two `split("=")` parts), had no comment or
  blank-line handling, and built the `eval()`-ed source without escaping
  quotes/backslashes in values. Now splits on the first `=` only, skips blank
  lines and `#`-prefixed comments, and escapes `\` and `"` in values.
- `format_date` (`libs/system.js`) documented `YY/MM/DD` and `YYYYMMDD` but only
  implemented `YYYY/MM/DD`. Both are now implemented.
- `write_text_to_file` (`libs/system.js`) always opened files in ASCII mode
  (throwing on characters outside the system codepage) and never closed the
  handle if `Write` threw. Added an optional `unicode` parameter (UTF-16LE,
  opt-in to stay backward compatible) and a `try/finally` around `Write`.
  Paired with `read_text_file`, which now opens with `TristateUseDefault` so it
  auto-detects a Unicode BOM without affecting plain-ASCII reads.
- `fill_sheet` (`libs/helpers.js`) indexed a 27-character `alphabet` string for
  its formatting-copy range, so sheets with more than 26 columns got an empty
  column letter and an invalid range. Added `_column_letter(n)`, a proper
  1-based-to-Excel-letter converter (`A`..`Z`, `AA`, `AB`, ...), and used it for
  that range.
- `do_in_access` (`libs/helpers.js`) declared `var db` twice — once for the
  database filename, once for `access.CurrentDb()`. Renamed the first to
  `database_path`.
- `minimist` logged `'procssing args'` (typo included) on every argument
  (`libs/minimist.js`). Removed the debug line.
- `minimist` threw when called with a single argument, because it read
  `opts['unknown']` unguarded. `opts` now defaults to `{}`, matching upstream
  minimist's optional-`opts` behaviour.
- `http_request` (`libs/system.js`) had no timeout and never exposed response
  headers. Added an optional `timeout` parameter (via
  `MSXML2.XMLHTTP`'s `setTimeouts`) and a third `responseHeaders` argument to
  the callback (`getAllResponseHeaders()`). It remains synchronous
  (`open(..., false)`) — a true async rewrite is tracked separately in
  `TODO.md` under Features.
- `core.js`'s `Array.prototype.indexOf` polyfill ignored a negative `start`
  (`start || 0`), unlike the spec, which treats a negative `fromIndex` as an
  offset from the end of the array. Now computes `Math.max(length + start, 0)`
  for negative values.
- `minitest.describe` tracked a `current` block name that nothing ever read.
  Removed the dead variable.
- `read_sheet_data` hardcoded `MAX_ROWS = 3000` / `MAX_COLUMNS = 100`. Both are
  now overridable via `params.max_rows` / `params.max_columns`.
- `bin/launcher.js` and `bin/tests/launcher.js` were near-identical copies that
  had already drifted once (different catch-all error messages). Removed the
  `bin/tests/` copy entirely; every test suite now runs through
  `bin/launcher.js` (`run-tests.bat` and `CLAUDE.md` updated accordingly), so
  there is nothing left to drift.
- `bin/launcher.bat` printed a joke banner and called `cscript.exe launcher.js`
  with a relative path, so it only worked when invoked from inside `bin/`.
  Rewritten to resolve `launcher.js` via `%~dp0` and forward all arguments,
  matching `dist/launcher.bat`.
- `http_request`'s `timeout` parameter (added earlier in this Unreleased
  section) never actually worked: it called `setTimeouts()` on
  `MSXML2.XMLHTTP.6.0`, which does not implement that method at all — it
  always threw "Object doesn't support this property or method" before the
  request was even sent. The one test covering it (`assert.throws(...)`)
  passed anyway because it only checked that *some* exception was thrown, not
  that it came from an actual timeout. Switched to `MSXML2.ServerXMLHTTP.6.0`,
  which does implement `setTimeouts()`, and confirmed manually that a request
  to an unroutable address now genuinely times out instead of hanging. The
  test now targets `192.0.2.1` (TEST-NET-1, RFC 5737) instead of relying on
  httpbin's `/delay/N` responding slower than a very short timeout.
- `crypto.js` was never listed in `libNames` in `build.js`, so `sha256`,
  `sha256_bytes`, and `hmac_sha256` were silently missing from
  `dist/launcher.js` despite having their own documented lib and test suite.
  Added `"crypto"` to `libNames`.

### Changed

- `bin/tests/test-ui.js` no longer has to be skipped wholesale in CI: it detects
  a headless run (`CI=true`, or `JSW_TEST_NO_DESKTOP`) and skips only the
  describes that open a window, so its progress-parsing tests run everywhere.
  `run-tests.bat` runs the suite unconditionally as a result.
- `build.js` bundles the new libs (`console`, `log`, `csv`, `win`), and `ui.js`
  injects `console.js` into generated HTAs alongside core/polyfills/system.
- `http_request()`'s method validation moved into a shared `_http_check_method`,
  so the accepted method list lives in one place. Behaviour is unchanged.
- `core.js` no longer defines `Ext`/`Ext.util.JSON`/`Ext.encode`/`Ext.decode`
  unconditionally — nothing in the project used them. Moved to a new opt-in
  `libs/ext.js` (`load("ext")`, after `load("core")`), with its own
  `test-ext.js` suite; `Ext.encode`/`Ext.decode` tests moved out of
  `test-core.js` accordingly. Added `"ext"` to `libNames` in `build.js`.
- `README.md`: refreshed "Project structure" (dropped the removed `templates/`
  folder; added `libs/ext.js`, `crypto.js`, `ui.js`, `minitest.js`,
  `build.js`/`dist/`, `examples/`), replaced the stale "Roadmap" checklist
  (everything on it had shipped except the `console.js` split, now pointing at
  `TODO.md`), documented the `load()`/`eval` scoping rule (previously only in
  `CLAUDE.md`), and noted the `Object.freeze`/`Object.isFrozen` no-op
  limitation in the polyfill list.

### Removed

- `bin/tests/test.js`, `bin/tests/test-httpconnect.js`, and their `.bat`
  wrappers (`test.bat`, `test-httpconnect.bat`) — manual pre-`minitest`
  scripts, superseded by the assertion-based `test-http.js`. Also removed
  `test-decorate.bat`, an orphaned wrapper with no matching `.js` file, and
  the empty, unused `httpconnect.properties` fixture.

## [2026-03-01] — UI, crypto, and the test framework

### Added

- `libs/ui.js` — `open_hta(options, onClose)`: builds and launches a native
  Windows HTA window through `mshta.exe`, with `jsw_return(value)` to hand a
  result back to the calling CScript process.
- `libs/polyfills.js` — extended compatibility layer: `Array.isArray/of/from`,
  `every`, `some`, `includes`, `findIndex`, `fill`, `flat`, `flatMap`;
  `String.prototype.endsWith/includes/repeat/padStart/padEnd/trimStart/trimEnd`;
  `Object.keys/values/entries/assign/create/freeze/isFrozen`; `Number.isNaN`,
  `isFinite`, `isInteger`, `parseInt`, `parseFloat`, `EPSILON`,
  `MAX_SAFE_INTEGER`, `MIN_SAFE_INTEGER`; `Math.sign/trunc/log2/log10/cbrt/
  hypot/clz32`; `Date.now`, `Date.prototype.toISOString`;
  `Function.prototype.bind`; and a `console` shim over `WScript.Echo`.
- `libs/crypto.js` — `sha256`, `sha256_bytes`, `hmac_sha256`, pure ES3 with no
  external dependencies.
- `libs/minitest.js` — minimal synchronous test framework (`describe`, `it`,
  `assert`, `_test.summary()`).
- `libs/system.js` file-system helpers: `read_text_file`, `file_exists`,
  `folder_exists`, `delete_file`, `create_folder`, `write_binary_file`,
  `read_binary_file`.
- `build.js` / `build.bat` — bundles every lib plus the bootstrap into
  `dist/launcher.js` and `dist/launcher.bat`, so a target machine needs only two
  files.
- `examples/hello-world.js` and `examples/run.bat`.
- Test suites `test-polyfills.js`, `test-filesystem.js`, `test-http.js`,
  `test-ui.js`, `test-crypto.js`, and the `run-tests.bat` runner.
- `README.md` rewritten: usage, project structure, polyfill table, and an
  explicit list of JScript features that can and cannot be polyfilled.

### Changed

- `http_request(url, method, callback, body, headers)` now accepts an optional
  request body and an optional headers object, and validates the method against
  `GET`/`POST`/`PUT`/`DELETE`.
- `bin/tests/launcher.js` reports the failing path (`cannot load file: <path>`)
  instead of a generic message.

### Removed

- `bin/Nuova cartella/` scratch folder (`cllist.js`, `test-winsock.*`, old
  `test.*`, `test.properties`).
- `index.html`, `README.txt`, `bin/README.txt`, `templates/REPORT_YYMMDD.xlsx`.

## [2022-02-24] — Project restructure

### Added

- `bin/launcher.js` and `bin/launcher.bat`: the `load()` + `eval()` module
  loader and the `log()` / `read_all_text_file()` bootstrap.
- `bin/tests/` with its own launcher copy, `test.js`, `test-httpconnect.js`,
  and batch wrappers.
- `libs/system.js`: `load_working_directory`, `save_working_directory`,
  `load_properties`, `write_text_to_file`, stdin/stdout helpers
  (`read_line`, `read`, `read_all`, `write_line`, `write`), `list_folders`,
  `randomString`, `format_date`, `parse_date`, `http_request`.

### Changed

- Everything moved out of the repository root into `bin/`, `libs/`, and
  `templates/`.

## [2021-10-07] — First draft

### Added

- `libs/core.js` — Array (`indexOf`, `filter`, `map`, `forEach`, `find`,
  `reduce`) and String (`trim`, `startsWith`) polyfills, Crockford's `json2`
  `JSON.stringify` / `JSON.parse`, and the `Ext.encode` / `Ext.decode`
  shorthands.
- `libs/helpers.js` — interactive prompts (`select_file_from_folder`,
  `select_files_from_folder`, `read_choice_from_input`,
  `read_date_from_input`) and COM automation (`do_in_excel`, `do_in_access`,
  `do_in_word`, `fill_sheet`, `read_sheet_data`, `execute_query`,
  `write_report_to_file`, `get_current_date_as_excel_text`).
- `libs/minimist.js` — vendored command-line argument parser.
- `cllist.js`, `test-winsock.*`, `test.*`, `index.html`, and the initial
  `templates/REPORT_YYMMDD.xlsx` report template.
- MIT `LICENSE`.
