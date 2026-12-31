# tools/

Maintainer-only build tooling. **Nothing in this folder is needed to run
jscriptowork.** A target machine still needs nothing but Windows — the shipped
artifact is plain JScript either way.

This is the one place in the project where Node.js and npm are allowed, and only
at *build* time. `build.js` (run under `cscript.exe`) remains the canonical
bundler; `build.bat` never calls anything in here.

## Setup

```bash
cd tools
npm install
```

## minify.mjs

Minifies a built bundle with [terser](https://terser.org/):

```bash
cscript.exe build.js            # on Windows: produces dist/launcher.js
node tools/minify.mjs           # produces dist/launcher.min.js
```

Options: `--in <file>` (default `dist/launcher.js`), `--out <file>` (default:
the input with `.min.js`), `--quiet`.

The terser settings are constrained by JScript 5.8 and by how the bundle is
loaded — the comment block at the top of `minify.mjs` explains each one. In
short:

- **ES5 output only.** ES6 syntax is a *parse* error in JScript, which kills the
  whole file rather than one line.
- **Top-level names are never mangled.** The bundle's public API *is* its set of
  top-level globals; user scripts are `eval`'d against them. Locals inside
  functions are mangled normally.
- **Property access is left alone** (`obj["default"]` is not collapsed to
  `obj.default`, object keys stay quoted): ES5 permits reserved words as
  property names, ES3 does not.

Before writing anything, the tool checks that every public top-level name found
in the input still appears in the output, and that the output parses as ES5
(via acorn). Both are smoke tests, not proof — only `cscript.exe` can prove
JScript accepts the file, which is why CI runs a test suite and an example
through the minified bundle on a `windows-latest` runner.

`dist/launcher.min.js` is deliberately not committed: `build.js` deletes and
recreates `dist/` on every run, so the file is transient by construction. It is
generated on demand and attached to GitHub releases.

## package-release.mjs

Builds everything a release ships into `release/` (gitignored):

```bash
node tools/package-release.mjs --version v1.2.3
```

It compiles and minifies the examples, adds a `.bat` for each, zips them with the
minified launcher, and runs the examples that need no window or input. It needs
`cscript.exe`; under Wine, set `JSW_CSCRIPT="wine cscript.exe"`.

## test-wine.sh

Runs the test suites on Linux, using Microsoft's own `cscript.exe` (JScript 5.7)
under Wine:

```bash
tools/test-wine.sh               # every suite, plus the minified bundle
tools/test-wine.sh core csv      # only these suites
```

Needs `wine` (32-bit), `winetricks` and `xvfb-run`. The first run creates its own
Wine environment in `~/.cache/jscriptowork-wine` and downloads Windows Script 5.7
through winetricks. Suites run in parallel, in a temporary copy of the project.
The minified bundle is tested only if `npm install` was run in `tools/`.

Tests that fail only under Wine are listed in `wine-known-failures.txt`. They are
reported, but only other failures make the script exit non-zero.

This is a quick check, not a replacement for CI: Windows has JScript 5.8, and
windows (HTA) and Office are not tested here.

## changelog-notes.mjs

Extracts one version's section from `CHANGELOG.md`, for use as GitHub release
notes:

```bash
node tools/changelog-notes.mjs v1.2.3               # to stdout
node tools/changelog-notes.mjs 1.2.3 --out notes.md
```

It exits non-zero when the version has no section, or the section is empty.
`.github/workflows/release.yml` runs it before creating the release, so a tag
whose CHANGELOG entry was never written fails the release instead of shipping
with empty notes.

