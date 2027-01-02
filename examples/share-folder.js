// share-folder.js - zip a folder, upload it anonymously, show the link as a QR
//
// ===========================================================================
//  READ THIS FIRST: the upload is PUBLIC and TEMPORARY.
//
//  The zip is sent to Litterbox (https://litterbox.catbox.moe), an anonymous,
//  no-signup file host. That means:
//    * anyone who has (or guesses) the URL can download the file - the host has
//      no login and no access control of any kind;
//    * the file expires on its own after EXPIRES_IN (72 hours as shipped, the
//      longest the host offers), and can disappear at any time;
//    * you are handing your data to a third party you do not control.
//
//  You can set a password, which encrypts the zip (AES-256) before it leaves
//  this computer. It protects the contents, not the names of the files, and only
//  as well as the password is hard to guess.
//
//  Never point this at anything confidential. The script asks for explicit
//  confirmation before it uploads anything.
// ===========================================================================
//
// What it does:
//   1. Asks for a folder on the console.
//   2. Asks for an optional password, hidden while you type it.
//   3. Zips it with tar.exe - built into Windows 10 1803 and later - through
//      exec_command() from libs/win.js. With a password, the zip is encrypted
//      and then checked; if that fails, nothing is uploaded.
//   4. Uploads the zip as multipart/form-data via MSXML2.ServerXMLHTTP, with
//      the request body assembled in ADODB.Stream (raw bytes cannot live in a
//      JScript string safely).
//   5. Prints the returned URL, draws it as a QR code on the console, and
//      opens a window showing the same QR so a phone can scan it.
//
// The QR code is generated locally by libs/qrcode.js. No image is fetched, so
// only the upload itself needs the network.
//
// Requirements: Windows 10 1803+ (for tar.exe), network access, and a desktop
// for the window. Opening an encrypted zip takes 7-Zip or similar: Windows
// Explorer generally cannot. There is deliberately no test suite for this - it needs all
// three, plus a human to scan the code.
//
// Run via:
//   examples\run.bat share-folder.js
//   cscript.exe bin\launcher.js examples\share-folder.js
//   cscript.exe dist\launcher.js examples\share-folder.js

load("core");
load("polyfills");
load("system");
load("win");
load("qrcode");
load("ui");

// Litterbox: anonymous, no signup, expiring. It answers with the bare URL.
var UPLOAD_URL   = "https://litterbox.catbox.moe/resources/internals/api.php";
var FILE_FIELD   = "fileToUpload";
var EXPIRES_IN   = "72h";                   // 1h, 12h, 24h or 72h
var FORM_FIELDS  = { reqtype: "fileupload", time: EXPIRES_IN };
var USER_AGENT   = "jscriptowork/1.0 (+https://github.com/danielemarsico/jscriptowork)";
// Milliseconds to find the host, connect, send and wait for the answer. Windows'
// own limits are too short for a big zip on a slow connection.
var TIMEOUTS     = { resolve: 30000, connect: 60000, send: 1800000, receive: 300000 };
var MAX_MEGABYTES = 100;                    // refuse anything sillier than this

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function fso() { return new ActiveXObject("Scripting.FileSystemObject"); }

function ask(prompt) {
    write_line(prompt);
    return read_line().trim();
}

function strip_trailing_slash(path) {
    return path.replace(/[\\\/]+$/, "");
}

function human_size(bytes) {
    if (bytes < 1024) { return bytes + " B"; }
    if (bytes < 1024 * 1024) { return (bytes / 1024).toFixed(1) + " KB"; }
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
}

function html_escape(s) {
    return s.replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;");
}

// tar.exe ships with Windows 10 1803 and later. Older machines need the
// Shell.Application "compressed folder" trick instead: create a file whose
// first 22 bytes are an empty-zip end-of-central-directory header, open it
// with Shell.Application.NameSpace(), call CopyHere(sourceFolder.Items()), and
// then poll the zip's item count because CopyHere returns immediately and
// copies in the background. That is a lot of fragile machinery, so this
// example requires tar.exe and says so rather than guessing.
function has_tar() {
    return exec_command("where tar.exe").exit_code === 0;
}

// Quotes `value` so a Windows program reads it back as one argument, unchanged:
// a quote needs a backslash, and so does every backslash just before a quote,
// the closing one included ("C:\" would otherwise swallow the next argument).
function quote_argument(value) {
    return '"' + value.replace(/(\\*)"/g, '$1$1\\"').replace(/(\\+)$/, "$1$1") + '"';
}

// vars(name) = value is how JScript sets a COM collection's item, but other
// JavaScript parsers reject it, the release minifier included. Hence the string.
var set_variable = new Function("vars", "name", "value", "vars(name) = value;");

// Zips `folder` into `zipPath`, encrypted when `password` is not empty. tar is
// run with -C so the archive contains the folder itself rather than the
// absolute path leading to it.
//
// The arguments travel in environment variables, which cmd /v:on puts in place
// of !NAME! only after it has parsed the line. Written into the command, a
// password or path holding & or % would be parsed as part of it.
//
// tar takes a password only from its command line or from a console, so other
// programs on this computer can see it for as long as tar runs.
function zip_folder(folder, zipPath, password) {
    var f    = fso().GetFolder(folder);
    var vars = new ActiveXObject("WScript.Shell").Environment("Process");

    var command = "tar.exe -a -c -f !JSW_ZIP!" +
                  (password ? " --options zip:encryption=aes256 --passphrase !JSW_PASSWORD!" : "") +
                  " -C !JSW_PARENT! !JSW_NAME!";
    var result;

    log("Zipping:  " + folder + (password ? " (encrypted)" : ""));

    try {
        set_variable(vars, "JSW_ZIP", quote_argument(zipPath));
        set_variable(vars, "JSW_PARENT", quote_argument(f.ParentFolder.Path));
        set_variable(vars, "JSW_NAME", quote_argument(f.Name));
        if (password) { set_variable(vars, "JSW_PASSWORD", quote_argument(password)); }

        result = exec_command('cmd.exe /v:on /s /c "' + command + '"');
    } finally {
        // Later child processes must not inherit the password.
        if (password) { try { vars.Remove("JSW_PASSWORD"); } catch (e) {} }
    }

    if (result.exit_code !== 0) {
        throw new Error("tar failed (exit " + result.exit_code + "): " +
                        (result.stderr || result.stdout || "no output"));
    }
    if (!file_exists(zipPath)) {
        throw new Error("tar reported success but produced no file at " + zipPath);
    }
}

// ---------------------------------------------------------------------------
// Password
// ---------------------------------------------------------------------------

// Reads a line without showing it. WSH cannot, so PowerShell does: Exec() shares
// this console with it. It answers with character codes, because text would go
// through the console's code page and could come back changed.
// Returns null when PowerShell is missing or not allowed to do this.
function read_hidden() {
    var script = "$s = Read-Host -AsSecureString; " +
                 "$m = [Runtime.InteropServices.Marshal]; " +
                 "$t = $m::PtrToStringBSTR($m::SecureStringToBSTR($s)); " +
                 "'JSW:' + (($t.ToCharArray() | ForEach-Object { [int]$_ }) -join ',') + ';'";
    var output;
    try {
        var child = new ActiveXObject("WScript.Shell").Exec(
            'powershell.exe -NoProfile -Command "' + script + '"');
        child.StdIn.Close();
        output = child.StdOut.ReadAll();
    } catch (e) {
        return null;
    }

    var match = /JSW:([\d,]*);/.exec(output);
    if (!match) { return null; }
    if (match[1] === "") { return ""; }

    var codes = match[1].split(",");
    var text  = "";
    for (var i = 0; i < codes.length; i++) { text += String.fromCharCode(Number(codes[i])); }
    return text;
}

function ask_hidden(prompt) {
    write(prompt);
    var text = read_hidden();
    if (text === null) {
        write_line("");
        write_line("(PowerShell is not available, so the password WILL SHOW as you type.)");
        write(prompt);
        text = read_line();
    }
    return text;
}

// Returns the password, or "" for none. Only plain ASCII is accepted: zip has no
// agreed encoding for anything else, so another program might not open the file.
// 99 characters is the most 7-Zip accepts for a zip.
function ask_password() {
    while (true) {
        var password = ask_hidden("Password (empty for none): ");
        if (password === "") { return ""; }

        if (!/^[\x20-\x7E]+$/.test(password)) {
            log("Use only unaccented letters, digits, spaces and common symbols.");
        } else if (password.length > 99) {
            log("Use at most 99 characters.");
        } else if (ask_hidden("Same password again: ") !== password) {
            log("The two passwords are different. Try again.");
        } else {
            return password;
        }
    }
}

// Reads `count` bytes from a binary stream as an array of numbers. They go
// through hex text because older versions of Windows refuse to turn them into an
// array directly ("VBArray expected").
function read_bytes(stream, count) {
    var node = new ActiveXObject("MSXML2.DOMDocument.6.0").createElement("bytes");
    node.dataType = "bin.hex";
    node.nodeTypedValue = stream.Read(count);
    var hex   = node.text;
    var bytes = [];
    for (var i = 0; i < hex.length; i += 2) { bytes.push(parseInt(hex.substr(i, 2), 16)); }
    return bytes;
}

function little_endian(bytes, offset, count) {
    var value = 0;
    for (var i = count - 1; i >= 0; i--) { value = value * 256 + bytes[offset + i]; }
    return value;
}

// True when every file in the zip is AES-encrypted, according to the zip's own
// directory. Folders and empty files have no contents to encrypt. Anything that
// cannot be read with certainty counts as not encrypted.
function zip_is_encrypted(zipPath) {
    var stream = new ActiveXObject("ADODB.Stream");
    stream.Type = 1;            // adTypeBinary
    stream.Open();
    try {
        stream.LoadFromFile(zipPath);

        // tar writes no zip comment, so the end record is the last 22 bytes.
        if (stream.Size < 22) { return false; }
        stream.Position = stream.Size - 22;
        var end = read_bytes(stream, 22);
        if (little_endian(end, 0, 4) !== 0x06054B50) { return false; }

        var count  = little_endian(end, 10, 2);
        var size   = little_endian(end, 12, 4);
        var offset = little_endian(end, 16, 4);
        // 0xFFFF means "see the zip64 record": too many files to check here.
        if (count === 0 || count === 0xFFFF || offset + size > stream.Size) { return false; }

        stream.Position = offset;
        var dir = read_bytes(stream, size);
        var at  = 0;
        for (var i = 0; i < count; i++) {
            if (at + 46 > dir.length || little_endian(dir, at, 4) !== 0x02014B50) { return false; }
            var encrypted = (dir[at + 8] & 1) === 1 && little_endian(dir, at + 10, 2) === 99;
            if (!encrypted && little_endian(dir, at + 24, 4) !== 0) { return false; }
            at += 46 + little_endian(dir, at + 28, 2) + little_endian(dir, at + 30, 2) +
                  little_endian(dir, at + 32, 2);
        }
        return true;
    } finally {
        stream.Close();
    }
}

// ---------------------------------------------------------------------------
// multipart/form-data upload
//
// The body is part text, part raw file bytes, so it is assembled in
// ADODB.Stream rather than in a string: a JScript string is UTF-16 and would
// mangle the bytes on the way through. Text parts are written to a text stream
// as us-ascii, then that stream is switched to binary mode and copied into one
// binary stream along with the file's own bytes.
// ---------------------------------------------------------------------------

function text_as_binary_stream(text) {
    var s = new ActiveXObject("ADODB.Stream");
    s.Type    = 2;              // adTypeText
    s.CharSet = "us-ascii";     // boundaries and headers are ASCII by definition
    s.Open();
    s.WriteText(text);
    s.Position = 0;
    s.Type     = 1;             // adTypeBinary - allowed only at position 0
    return s;
}

function file_as_binary_stream(path) {
    var s = new ActiveXObject("ADODB.Stream");
    s.Type = 1;                 // adTypeBinary
    s.Open();
    s.LoadFromFile(path);
    s.Position = 0;
    return s;
}

// `fields` holds the plain form fields to send before the file. Names and values
// must be ASCII without quotes or line breaks: they are written as they are.
function upload_file(url, path, fileField, fields) {
    var boundary = "----jscriptowork" + (new Date()).getTime();
    var name     = fso().GetFile(path).Name;

    var head = "";
    for (var key in fields) {
        if (!fields.hasOwnProperty(key)) { continue; }
        head += "--" + boundary + "\r\n" +
                'Content-Disposition: form-data; name="' + key + '"' + "\r\n\r\n" +
                fields[key] + "\r\n";
    }
    head += "--" + boundary + "\r\n" +
            'Content-Disposition: form-data; name="' + fileField +
            '"; filename="' + name + '"' + "\r\n" +
            "Content-Type: application/zip\r\n\r\n";
    var tail = "\r\n--" + boundary + "--\r\n";

    var headStream = null, fileStream = null, tailStream = null, body = null;

    try {
        headStream = text_as_binary_stream(head);
        fileStream = file_as_binary_stream(path);
        tailStream = text_as_binary_stream(tail);

        body = new ActiveXObject("ADODB.Stream");
        body.Type = 1;
        body.Open();
        headStream.CopyTo(body);
        fileStream.CopyTo(body);
        tailStream.CopyTo(body);
        body.Position = 0;

        var request = new ActiveXObject("MSXML2.ServerXMLHTTP.6.0");
        request.open("POST", url, false);
        request.setTimeouts(TIMEOUTS.resolve, TIMEOUTS.connect, TIMEOUTS.send, TIMEOUTS.receive);
        request.setRequestHeader("Content-Type", "multipart/form-data; boundary=" + boundary);
        request.setRequestHeader("User-Agent", USER_AGENT);
        request.send(body.Read());

        return { status: request.status, text: String(request.responseText) };

    } finally {
        // Close every stream that was opened, on the error path too.
        if (headStream) { try { headStream.Close(); } catch (e) {} }
        if (fileStream) { try { fileStream.Close(); } catch (e) {} }
        if (tailStream) { try { tailStream.Close(); } catch (e) {} }
        if (body)       { try { body.Close();       } catch (e) {} }
    }
}

// ---------------------------------------------------------------------------
// 1. Pick a folder
// ---------------------------------------------------------------------------

log("=== share-folder ===");
log("");

if (!has_tar()) {
    log("tar.exe was not found on PATH.");
    log("It ships with Windows 10 1803 and later; on an older machine this");
    log("example cannot zip the folder. See the comment above has_tar().");
    WScript.Quit(1);
}

var folder = strip_trailing_slash(ask("Folder to share: "));
if (folder === "") {
    log("Nothing entered - stopping.");
    WScript.Quit(1);
}
if (!folder_exists(folder)) {
    log("No such folder: " + folder);
    WScript.Quit(1);
}

log("");
log("A password encrypts the zip. Use a long one: the file will be public.");
var password = ask_password();
log("");

// ---------------------------------------------------------------------------
// 2. Zip it
// ---------------------------------------------------------------------------

var tempFolder = fso().GetSpecialFolder(2).Path;
var zipPath    = tempFolder + "\\jsw_share_" + (new Date()).getTime() + ".zip";

try {
    zip_folder(folder, zipPath, password);
    if (password && !zip_is_encrypted(zipPath)) {
        throw new Error("the zip is not fully encrypted");
    }
} catch (e) {
    log("Could not create the zip: " + e.message);
    if (password) {
        log("Nothing was uploaded. An older tar.exe may not support encryption:");
        log("run  tar.exe --version  to see yours (3.8.9 is known to work).");
    }
    if (file_exists(zipPath)) { delete_file(zipPath); }
    WScript.Quit(1);
}

var zipSize = fso().GetFile(zipPath).Size;
log("Created:  " + zipPath + " (" + human_size(zipSize) + ")");
log("");

if (zipSize > MAX_MEGABYTES * 1024 * 1024) {
    log("That is " + human_size(zipSize) + ", over this example's " +
        MAX_MEGABYTES + " MB limit. Stopping.");
    delete_file(zipPath);
    WScript.Quit(1);
}

// ---------------------------------------------------------------------------
// 3. Confirm, then upload
// ---------------------------------------------------------------------------

log("About to upload to " + UPLOAD_URL + ".");
log("");
log("  The file becomes PUBLIC: anyone with the link can download it.");
if (password) {
    log("  The contents are encrypted, but the file names can still be read.");
} else {
    log("  There is no password: they can open it too.");
}
log("  There is no way to un-share it.");
log("  It expires on its own after " + EXPIRES_IN + ".");
log("");

var answer = ask("Type 'yes' to upload, anything else to stop: ");
if (answer.toLowerCase() !== "yes") {
    log("Not uploading. The zip is still at " + zipPath);
    WScript.Quit(0);
}

log("Uploading " + human_size(zipSize) + "... (this can take minutes)");
var uploadStart = (new Date()).getTime();

var response;
try {
    response = upload_file(UPLOAD_URL, zipPath, FILE_FIELD, FORM_FIELDS);
} catch (e) {
    log("Upload failed after " + Math.round(((new Date()).getTime() - uploadStart) / 1000) +
        " seconds: " + e.message.trim());
    log("Check that https://litterbox.catbox.moe opens in a browser. If it does not,");
    log("the site is down or blocked on this network.");
    delete_file(zipPath);
    WScript.Quit(1);
}

if (response.status < 200 || response.status >= 300) {
    log("Upload rejected: HTTP " + response.status);
    log(response.text);
    delete_file(zipPath);
    WScript.Quit(1);
}

var link = response.text.replace(/^\s+|\s+$/g, "");
if (!/^https?:\/\//.test(link)) {
    log("The host answered with something that is not a URL:");
    log(response.text);
    delete_file(zipPath);
    WScript.Quit(1);
}

delete_file(zipPath);

log("");
log("Uploaded: " + link);
if (password) {
    log("Send the password separately, not along with the link. Opening the zip");
    log("takes 7-Zip or similar; Windows Explorer generally cannot.");
}
log("");

// ---------------------------------------------------------------------------
// 4. Show the link as a QR code - encoded locally, no image fetched
// ---------------------------------------------------------------------------

var qr = qr_encode(link, { ec_level: "M" });
log(qr_to_ascii(qr));

open_hta(
    {
        title:  "Share folder",
        width:  400,
        height: 520,

        style:
            "body   { font-family: Segoe UI, Arial, sans-serif;" +
            "         display: flex; flex-direction: column;" +
            "         align-items: center; justify-content: center;" +
            "         background: #f0f4f8; margin: 0; }" +
            "table  { border: 1px solid #d0d7de; border-radius: 4px; }" +
            "p      { color: #2d3748; font-size: 12px; word-break: break-all;" +
            "         max-width: 340px; text-align: center; margin: 12px 0; }" +
            "small  { color: #718096; font-size: 11px; }" +
            "button { padding: 8px 28px; font-size: 14px; cursor: pointer;" +
            "         background: #0078d4; color: #fff;" +
            "         border: none; border-radius: 4px; }",

        body:
            qr_to_html(qr, { scale: 6, quiet_zone: 3 }) +
            "<p>" + html_escape(link) + "</p>" +
            "<p><small>" + (password ? "password-protected" : "public") +
            " and temporary &middot; " + html_escape(human_size(zipSize)) +
            " &middot; QR generated offline</small></p>" +
            "<button onclick=\"jsw_return(true)\">Close</button>"
    },
    function(result) {
        log("Window closed.");
    }
);
