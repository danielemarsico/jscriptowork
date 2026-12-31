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

### Password-protected uploads in `share-folder.js`

Goal: an optional password, set by the user on the console, that encrypts the
zip before it is uploaded. Proposed behaviour: ask twice, hide the input
(through PowerShell; WSH cannot), an empty password uploads unencrypted as now,
never put the password in the link or QR code, and stop without uploading if
encryption fails. File names inside an encrypted zip stay readable, and Windows
Explorer generally cannot open AES zips (7-Zip can).

- [ ] **First: test whether Windows' own `tar.exe` can write AES-256 zips.** It
      works with bsdtar 3.7.2 on Linux; Microsoft's build may lack it. In `cmd`:

      ```bat
      cd /d %TEMP%
      echo hello > enc-test.txt
      tar.exe -a -c -f enc-test.zip --options zip:encryption=aes256 --passphrase test123 enc-test.txt
      tar.exe -xOf enc-test.zip --passphrase test123 enc-test.txt
      tar.exe --version
      ```

      Passed on GitHub's Windows Server 2022, Server 2025 and Windows 11 (ARM)
      machines, all with bsdtar 3.8.9 (2026-12-31). Still to run on an ordinary
      PC; older builds may differ, so the script must check on every run.

      Printing `hello` with no errors means it works: use `tar.exe` and drop the
      options below. The password is then on tar's command line while it runs.

If the test fails, do **one** of these:

- [ ] **Option 1 (preferred): PowerShell writes the AES-256 zip** with .NET's
      own encryption. Nothing to install, a standard zip, and no password on a
      command line. More code to write and test; some company PCs restrict
      PowerShell.
- [ ] **Option 2: 7-Zip, when installed.** Least code, and `.7z` can hide the
      file names too, but it breaks the "nothing but Windows" promise.
- [ ] **Option 3: upload a web page that decrypts itself.** The recipient needs
      only a browser, so it is the best fit for phones scanning the QR code. The
      most work. Check first that Litterbox opens an uploaded page in the
      browser instead of downloading it or showing it as text.
- [ ] **Option 4 (not recommended): ZipCrypto through `tar.exe`**
      (`zip:encryption=zipcrypt`). Opens in Explorer, but is easy to crack, so
      it is unsuitable for a public link. Also untested on Windows.

### Website

- [ ] **Ko-fi donate button on the landing page.**
      **Blocked: needs the Ko-fi handle from the repo owner.** The markup is
      already in `docs/index.html` — a plain styled `.kofi` link in the header
      (no widget script, so the page stays self-contained), carrying `hidden`
      and a `<!-- TODO: ko-fi handle -->` comment. To finish: set the `href` to
      `https://ko-fi.com/<HANDLE>` and remove the `hidden` attribute.
