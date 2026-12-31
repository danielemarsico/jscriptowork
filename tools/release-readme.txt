jscriptowork @VERSION@
https://github.com/danielemarsico/jscriptowork

Automation scripts for Windows, with nothing to install.


TRY THE EXAMPLES

Extract the whole zip first, then double-click a .bat file in "examples".
Each example works on its own: copy its .js and .bat anywhere.

  hello-world            opens a window
  progress-window        opens a window with a progress bar
  qr-code-generator      turns a web address into a QR code, offline
  csv-report             reads, filters and writes CSV files
  system-info            shows details about this computer
  json-encode-decode     JSON, including a download from a test website
  base64-encode-decode   base64 for text and files
  share-folder           zips a folder and uploads it to a PUBLIC website;
                         asks for an optional password, and for a "yes" first


RUN YOUR OWN SCRIPT

  launcher.bat myscript.js

launcher.js holds every library, minified, so your script needs no others.
A readable launcher.js is available on the releases page, for debugging.


IF WINDOWS SHOWS A SECURITY WARNING

The files are not signed, so Windows may warn about them. To avoid a warning
for each file: right-click the zip, choose Properties, tick Unblock, press OK,
and then extract it. Only do this if you trust where you got the zip from.


LICENCE

MIT, see LICENSE. Includes minimist, also MIT.
