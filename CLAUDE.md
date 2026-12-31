# CLAUDE.md

Guidance for Claude Code (and any other agent) working in this repository.

## What this project is

`jscriptowork` is a small framework that makes Windows Script Host (`cscript.exe`)
usable for real automation work. WSH runs **JScript 5.8**, an ES3-era engine, so
the project ships a polyfill layer, a set of helpers (file system, HTTP, Office
COM automation, SHA-256, HTA-based GUIs), a minimal test framework, and a build
step that bundles everything into a single distributable launcher.

There is **no npm, no package.json, no node_modules**. Nothing here runs under
Node.js. The runtime is `cscript.exe` on Windows.

## Repository layout

```
bin/
  launcher.js         entry point: defines log(), load(), read_all_text_file(), then evals the target script
  launcher.bat        batch wrapper
  tests/
    test-*.js         test suites (see "Testing"); run through bin/launcher.js
    run-tests.bat     runs every suite in order
libs/
  core.js             ES5 baseline: Array/String basics + Crockford json2
  ext.js              Ext.util.JSON / Ext.encode / Ext.decode compatibility shim (unused elsewhere)
  polyfills.js        extended layer: Array/String/Object/Number/Math/Date/Function
  console.js          console.log/info/warn/error/debug, routed through log()
  log.js              log() levels + tee to a file; REPLACES the launcher's log()
  csv.js              csv_parse/csv_format/read_csv_file/write_csv_file
  win.js              registry, processes (WMI), command execution with captured output
  system.js           stdin/stdout, file system, binary files, HTTP, date formatting
  helpers.js          interactive prompts + Excel / Access / Word COM automation
  crypto.js           sha256, sha256_bytes, hmac_sha256
  base64.js           base64_encode/decode, base64_encode_bytes/decode_bytes (no native btoa/atob)
  qrcode.js           QR code encoder (ISO/IEC 18004) + ASCII/HTML/SVG renderers
  ui.js               open_hta(): native Windows GUI windows via mshta.exe
  minimist.js         command-line argument parser (vendored)
  minitest.js         describe / it / assert / skip test framework
build.js              bundles libs + launcher into dist/; --compile makes a standalone script
tools/                maintainer-only, build-time Node tooling (minifier, changelog notes)
studies/              findings notes + runnable spikes; nothing here ships
dist/                 generated: launcher.js (all libs inlined) + launcher.bat
examples/             runnable examples
```

## How code loading works — read this before editing any lib

`bin/launcher.js` defines:

```js
function load(modulename){
    var path = ROOT_FOLDER + "/libs/" + modulename + ".js";
    var lib  = read_all_text_file(path);
    eval(lib);            // <-- eval happens INSIDE load()'s function scope
}
```

The `eval()` runs inside `load()`'s scope, not at global scope. Consequences that
bite every time:

1. **Declare public functions as bare assignments, never as declarations.**

   ```js
   my_helper = function(a, b) { ... };   // GOOD — becomes a global
   function my_helper(a, b) { ... }      // BAD  — dies with load()'s scope
   ```

   A declaration is not merely bad style here: it is reachable from
   `dist/launcher.js`, where libs are inlined at top level, and invisible
   through `bin/launcher.js`, where they are not — so the same script works
   against one launcher and not the other. Anything a caller is meant to use,
   including a lib's own tables and constants, must be a bare assignment.

2. **Private helpers must be prefix-namespaced, not IIFE-wrapped.** JScript's
   `eval` does not reliably preserve closure scope for function declarations
   inside an IIFE — inner helpers silently return `undefined`. See the note at
   the top of `libs/crypto.js`; it uses `_sha256_*` prefixes instead.
   `libs/minitest.js` gets away with an IIFE because it only assigns the
   *result* to a global.

3. **User scripts are also `eval`'d** (inside the launcher's bootstrap IIFE), so
   a top-level `var x` in a test file is local to that IIFE. To override a
   library global from a test (e.g. stubbing `read_line`), assign **without**
   `var`.

## Hard language constraints (JScript 5.8)

Anything in the "cannot be polyfilled" table in `README.md` is a syntax error and
will break the whole file at parse time. In practice, never write:

`let` / `const` · arrow functions · template literals · destructuring · spread or
rest · `class` · `for...of` · default parameters · `async` / `await` / `Promise`
· generators · `import` / `export` · `Symbol` · `WeakMap` / `WeakSet` · `?.` ·
`??` · trailing commas in object/array literals · getters/setters in object
literals · reserved words as bare property names (use `obj['default']`).

Additional runtime traps:

- **`str[i]` does not work.** Use `str.charAt(i)`. This has bitten
  `libs/minimist.js` before (`arg.slice(-1)[0]` in short-flag parsing, since
  fixed) and it fails silently, as `undefined`, rather than throwing where the
  mistake is.
- `typeof someDate` is `"object"`, never `"date"`. Test dates with
  `instanceof Date` or `Object.prototype.toString.call(d)`.
- No `setTimeout`/`setInterval` — everything is synchronous.
- `'use strict'` parses but is not enforced.
- Bit operations are 32-bit signed; `crypto.js` relies on `| 0` and `>>> 0`.

## Writing library code

- ES3 syntax only, 4-space indent, `snake_case` for public helpers
  (`write_text_to_file`, `read_sheet_data`), `_prefixed_snake_case` for private
  ones.
- Guard every polyfill with a feature check (`if (!Array.prototype.x) { ... }`).
- COM objects come from `new ActiveXObject("...")`. Always `Close()` / `Quit()`
  what you open, including on the error path.
- Adding a new lib means adding its name to `libNames` in `build.js` (and to
  `htaLibNames` too if HTAs need it).

## Testing

Tests use `libs/minitest.js`:

```js
load("core"); load("polyfills"); load("minitest");

describe("thing", function() {
    it("does something", function() { assert.equal(1 + 1, 2); });
    skip("does something else", "reason it is skipped");
});

_test.summary();               // required at the end of every suite
_test.summary({ exit: true }); // also sets the process exit code (0/1; 1 too when
                                // no test ran at all) — every
                                // suite in bin/tests/ uses this form so a
                                // runner (run-tests.bat, CI) can detect failure
```

Available assertions: `assert.ok`, `notOk`, `equal` (strict `!==`), `notEqual`,
`deepEqual` (JSON-string comparison), `throws`, `doesNotThrow`.
`skip(name, reason)` records a test as skipped without failing the run — use it
for known bugs and for anything that needs Office, a network, or a human.

Run everything from a Windows shell:

```bat
bin\tests\run-tests.bat
```

Or double-click `test-windows.bat`: every suite including the window and network
tests, on a temporary copy, with a report in `test-results-windows.txt`.

Or a single suite:

```bat
cscript.exe bin\launcher.js bin\tests\test-core.js
```

**On Linux, run `tools/test-wine.sh`** (see `tools/README.md`). It runs the suites
on Microsoft's JScript 5.7 under Wine; failures listed in
`tools/wine-known-failures.txt` are expected there. It is a quick check, not
proof: Windows has JScript 5.8, and HTA windows and Office are not covered. State
plainly that a change was tested under Wine and not on Windows. Where Wine is not
available, update the matching suite and say that it was not executed. CI (`.github/workflows/tests.yml`) runs on a
`windows-latest` and a `windows-2022` GitHub Actions runner (the newer and the
older JScript engine), which do have `cscript.exe`, and
invokes `bin\tests\run-tests.bat` directly; it sets `CI=true`, which
`run-tests.bat` uses to skip the final `pause`, `test-http.js` uses to switch
to its offline stub (so the job isn't at the mercy of httpbin.org's uptime),
and `test-ui.js` uses to skip the describes that open a window while still
running its parsing tests.

Suites and what they need:

| Suite | Needs |
|---|---|
| `test-core.js` | nothing |
| `test-ext.js` | nothing |
| `test-polyfills.js` | nothing |
| `test-minitest.js` | nothing |
| `test-crypto.js` | nothing |
| `test-base64.js` | nothing |
| `test-qrcode.js` | nothing |
| `test-minimist.js` | nothing |
| `test-console.js` | nothing |
| `test-csv.js` | temp folder write access (parsing tests need nothing) |
| `test-system.js` | temp folder write access |
| `test-filesystem.js` | temp folder write access |
| `test-log.js` | temp folder write access (level tests use a captured sink) |
| `test-helpers.js` | temp folder write access (Office parts are skipped) |
| `test-win.js` | writes under `HKCU\Software\jscriptowork_test`, spawns `cmd.exe`; no admin rights needed |
| `test-build.js` | spawns `cscript.exe build.js` as a subprocess (regenerates `dist/`) |
| `test-office.js` | **opt-in**: everything skips unless `JSW_TEST_OFFICE=1`. With it set, launches real Excel / Word / Access, probing each independently |
| `test-http.js` | network access to httpbin.org — or set `JSW_TEST_HTTP_OFFLINE=1` (or `CI=true`) to use a local stub instead. The async/binary tests have no stub and skip themselves offline |
| `test-ui.js` | interactive desktop for the window tests; they skip themselves when `CI=true` (or `JSW_TEST_NO_DESKTOP` is set), and the progress-parsing tests always run |

## Build

```bat
build.bat            :: or: cscript.exe build.js
```

`build.js` also compiles a single script into a standalone bundle:

```bat
cscript.exe build.js --compile myscript.js [--out path.js] [--all-libs]
```

It scans for `load("name")` calls, inlines those libs **in `libNames` order**
(load order matters: `core` before `polyfills`, `console` before `log`),
prepends the same bootstrap `dist/launcher.js` uses, and appends the script
body at top level. A `load()` with a non-literal argument, or `--all-libs`,
inlines everything; a `load()` naming a lib that does not exist is a hard
error. `_jsw_hta_inline_libs` is emitted only when `ui` is among the inlined
libs. Both output paths (`dist/` and `--compile`) share the same emitters —
`bootstrapLines`, `htaInlineLibsLines`, `inlinedLibLines` — so they cannot
drift apart.

`build.js` parses its own arguments with `libs/minimist.js`, loaded through
`new Function(src)()` rather than `eval` — build.js runs directly under
`cscript.exe`, with no launcher and therefore no `load()`, and `eval` inside its
IIFE is exactly the shape that loses a lib's inner function declarations (see
the note at the top of `libs/crypto.js`). If minimist can't be loaded, a
long-flags-only fallback parser takes over, so a broken lib can never take the
build with it.

Regenerates `dist/launcher.js` (every lib inlined, `load()` becomes a no-op, HTA
libs embedded as an escaped string) and `dist/launcher.bat`. `dist/` is
committed, so regenerate and commit it whenever `libs/` changes. `build.js`
deletes and recreates `dist/` wholesale, so nothing else may live in there.

`tools/` is the one exception to "no npm": maintainer-only, build-time-only
tooling. `node tools/minify.mjs` minifies `dist/launcher.js` into
`dist/launcher.min.js` (gitignored — `build.js` would wipe it anyway). It is
opt-in, `build.bat` never calls it, and the artifact stays plain JScript. If you
touch its terser settings, read the comment block at the top of the file first:
top-level names must never be mangled (they are the bundle's API, and user
scripts are `eval`'d against them), output must be ES5, and property rewriting
must stay off (ES3 rejects reserved words as bare property names).

## Releasing

Versioning convention: **`vMAJOR.MINOR.PATCH`** git tags (semver, `v` prefix).

1. Promote the CHANGELOG's `Unreleased` section to `## [X.Y.Z] - YYYY-MM-DD`
   and open a fresh empty `Unreleased` above it.
2. Make sure `dist/` was rebuilt from the current `libs/` and committed.
3. Tag and push: `git tag vX.Y.Z && git push origin vX.Y.Z`.

The tag push triggers `.github/workflows/release.yml` on a `windows-latest`
runner: it runs the full suite, builds the release files with
`tools/package-release.mjs`, smoke-tests both bundles and the examples that need
no window or input, reads the release notes out of the CHANGELOG
(`node tools/changelog-notes.mjs`, which **fails the release** if the version
has no section — that is what keeps the CHANGELOG from falling behind), and
creates the GitHub Release with three assets: `jscriptowork-vX.Y.Z.zip`
(minified launcher plus compiled, minified examples), `launcher.min.js` and
`launcher.js`. Run the workflow by hand first for a dry run that publishes
nothing. A new example must be listed in `EXAMPLES` in
`tools/package-release.mjs`, and in `tools/release-readme.txt`.

## Conventions for changes

- Keep `README.md`, `CHANGELOG.md`, and `TODO.md` in step with the code:
  new feature → CHANGELOG entry under `Unreleased`; bug found but not fixed →
  `TODO.md` entry, and a `skip()`-ed test documenting the intended behaviour.
- Prefer fixing a lib over working around it in a caller.
- Do not add Node.js tooling, transpilers, or dependencies without being asked —
  the point of the project is that a target machine needs nothing but Windows.
