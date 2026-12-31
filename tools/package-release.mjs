// tools/package-release.mjs - build everything a GitHub release ships.
//
//   node tools/package-release.mjs --version v1.2.3
//
// Output, in release/ (gitignored):
//   jscriptowork-v1.2.3.zip   minified launcher + compiled, minified examples
//   launcher.min.js           the library alone, minified
//   launcher.js               the library alone, readable
//   jscriptowork-v1.2.3/      the zip's contents, unpacked
//
// Needs cscript.exe, because build.js does the bundling. Off Windows, point
// JSW_CSCRIPT at one, e.g. JSW_CSCRIPT="wine cscript.exe" with the environment
// tools/test-wine.sh sets up.
//
// After packaging, it runs the examples that need no window and no input, and
// checks what they print: cscript.exe's exit code alone does not reveal every
// script error.

import { spawnSync } from "node:child_process";
import { closeSync, copyFileSync, existsSync, mkdirSync, openSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const WINDOWS = process.platform === "win32";
const CSCRIPT = (process.env.JSW_CSCRIPT || "cscript.exe").split(" ");

// Example -> text its output must contain. The others open a window or wait for
// input, so they are only listed; an example missing here fails the packaging.
const EXAMPLES = {
    "base64-encode-decode": "File round-trip OK: true",
    "csv-report": "log file written to",
    "json-encode-decode": "Decoded tags:",
    "system-info": "temp      :",
    "hello-world": null,
    "progress-window": null,
    "qr-code-generator": null,
    "share-folder": null,
};

function fail(msg) { console.error("package-release: " + msg); process.exit(1); }

// Output goes to a file, not a pipe: under Wine, background services inherit a
// pipe and keep it open long after the script has ended.
function run(cmd, args, options) {
    const log = join(tmpdir(), "jsw-package-" + process.pid + ".log");
    const fd = openSync(log, "w");
    const r = spawnSync(cmd, args, { cwd: ROOT, stdio: ["ignore", fd, fd], timeout: 120000, ...options });
    closeSync(fd);
    const out = readFileSync(log, "utf8");
    rmSync(log);
    if (r.error) { fail(cmd + ": " + r.error.message); }
    if (r.status !== 0 || /Microsoft JScript (runtime|compilation) error/.test(out)) {
        fail(cmd + " " + args.join(" ") + " failed (exit " + r.status + ")\n" + out);
    }
    return out;
}

const cscript = (args) => run(CSCRIPT[0], [...CSCRIPT.slice(1), "//nologo", ...args]);
const minify = (from, to) => run(process.execPath, [join("tools", "minify.mjs"), "--quiet", "--in", from, "--out", to]);
const writeCrlf = (path, lines) => writeFileSync(path, lines.join("\r\n") + "\r\n");

const at = process.argv.indexOf("--version");
const version = at > 0 ? process.argv[at + 1] : "";
if (!/^v[0-9A-Za-z.-]+$/.test(version || "")) { fail("usage: node tools/package-release.mjs --version v1.2.3"); }

const names = readdirSync(join(ROOT, "examples")).filter(f => f.endsWith(".js")).map(f => f.slice(0, -3)).sort();
for (const n of names) {
    if (!(n in EXAMPLES)) { fail("examples/" + n + ".js is not listed in EXAMPLES in tools/package-release.mjs"); }
}

const OUT = join(ROOT, "release");
const folder = "jscriptowork-" + version;
const stage = join(OUT, folder);
rmSync(OUT, { recursive: true, force: true });
mkdirSync(join(stage, "examples"), { recursive: true });

// --- the library -----------------------------------------------------------
cscript(["build.js"]);
minify("dist/launcher.js", join(OUT, "launcher.min.js"));
copyFileSync(join(ROOT, "dist", "launcher.js"), join(OUT, "launcher.js"));
copyFileSync(join(OUT, "launcher.min.js"), join(stage, "launcher.js"));
writeCrlf(join(stage, "launcher.bat"), ["@echo off", "cscript.exe //nologo \"%~dp0launcher.js\" %*"]);

// --- the examples ----------------------------------------------------------
for (const n of names) {
    const full = join(OUT, n + ".bundled.js");
    cscript(["build.js", "--compile", "examples\\" + n + ".js", "--out", "release\\" + n + ".bundled.js"]);
    if (!existsSync(full)) { fail("build.js --compile produced nothing for " + n); }
    minify(full, join(stage, "examples", n + ".js"));
    rmSync(full);
    writeCrlf(join(stage, "examples", n + ".bat"),
        ["@echo off", "cscript.exe //nologo \"%~dp0" + n + ".js\" %*", "pause"]);
}

// --- texts -----------------------------------------------------------------
const crlf = (s) => s.replace(/\r?\n/g, "\r\n");
writeFileSync(join(stage, "LICENSE"), crlf(readFileSync(join(ROOT, "LICENSE"), "utf8")));
writeFileSync(join(stage, "README.txt"),
    crlf(readFileSync(join(ROOT, "tools", "release-readme.txt"), "utf8").replace(/@VERSION@/g, version)));

// --- check, then zip -------------------------------------------------------
for (const n of names) {
    if (EXAMPLES[n] === null) { console.log("not run : " + n + " (needs a window or input)"); continue; }
    const file = join(stage, "examples", n);
    const out = WINDOWS
        ? run("cmd.exe", ["/d", "/c", relative(ROOT, file + ".bat")])
        : cscript([relative(ROOT, file + ".js")]);
    if (!out.includes(EXAMPLES[n])) { fail(n + " did not print \"" + EXAMPLES[n] + "\":\n" + out); }
    console.log("ran ok  : " + n);
}

const zip = folder + ".zip";
if (WINDOWS) {
    // By full path: Git's GNU tar, which cannot write zip files, may come first in PATH.
    run(join(process.env.SystemRoot, "System32", "tar.exe"), ["-a", "-c", "-f", zip, folder], { cwd: OUT });
} else {
    run("zip", ["-qr", zip, folder], { cwd: OUT });
}
console.log("written : release/" + zip + ", release/launcher.min.js, release/launcher.js");
