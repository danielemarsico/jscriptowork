# TODO

Known bugs, gaps, and planned work. Items marked **[test]** have a `skip()`-ed
test in `bin/tests/` that documents the intended behaviour — un-skip it once the
bug is fixed.

## Features

- [ ] `http_request()` itself is still synchronous (`open(..., false)`), on
      purpose: its signature and callback shape are what every existing caller
      and the test suite's offline stub are built on. Real async lives alongside
      it as `http_request_async()` / `http_wait_all()`. Revisit only if the
      synchronous entry point becomes the bottleneck.

## Testing and tooling

- [ ] **`read_binary_file()` fails on older Windows with "VBArray expected".**
      Seen on Windows Server 2022 (7 of 40 tests in `test-filesystem.js`); works
      on Server 2025, which is what CI runs. `new VBArray(stream.Read())` is the
      cause, so `_http_response_bytes()` in `libs/system.js` is likely affected
      too. Fix: convert through `bin.hex`, as `read_bytes()` in
      `examples/share-folder.js` does, and add `windows-2022` to CI.

- [ ] **`do_in_access` cannot open a database outside `CURRENT_FOLDER`.** It
      builds its path as `CURRENT_FOLDER + "/" + database_filename`, so an
      absolute path becomes nonsense and a database anywhere else is
      unreachable. Fix: use the argument as-is when it is already absolute
      (`^[A-Za-z]:\\`, `^\\\\`), and keep the `CURRENT_FOLDER` prefix only for a
      bare filename — that keeps every existing caller working.
      **[test]** → `bin/tests/test-office.js`,
      `skip("opens a database given as an absolute path")`

## New feature and improvements

Design decisions already taken are recorded inline so the work can start
without re-litigating them. The recurring constraint across all of these is the
project's core promise (README / CLAUDE.md): **a target machine needs nothing
but Windows** — no Node.js, no npm, at *run* time. Where a task relaxes that, it
says so and confines the relaxation to build/maintainer time.

### Website

- [ ] **Ko-fi donate button on the landing page.**
      **Blocked: needs the Ko-fi handle from the repo owner.** The markup is
      already in `docs/index.html` — a plain styled `.kofi` link in the header
      (no widget script, so the page stays self-contained), carrying `hidden`
      and a `<!-- TODO: ko-fi handle -->` comment. To finish: set the `href` to
      `https://ko-fi.com/<HANDLE>` and remove the `hidden` attribute.
