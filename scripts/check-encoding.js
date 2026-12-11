// Fails the build when a source file contains garbled ("mojibake") characters
// or, for Apps Script files, any non-ASCII byte at all.
// Usage: node scripts/check-encoding.js [--ascii] file1 file2 ...
//   --ascii  = file must be pure ASCII (use \uXXXX escapes for special characters)
const fs = require('fs');
const args = process.argv.slice(2);
const ascii = args[0] === '--ascii';
const files = ascii ? args.slice(1) : args;
const MOJIBAKE = /[\u0080-\u009f]|â€|Ã[\u0080-¿]|Â[ -¿]|ï»¿|�/;
let bad = 0;
files.forEach(function (f) {
  const buf = fs.readFileSync(f);
  let text;
  try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch (e) { console.error('::error file=' + f + '::not valid UTF-8'); bad++; return; }
  text.split('\n').forEach(function (line, i) {
    if (ascii && /[^\x00-\x7f]/.test(line)) { console.error('::error file=' + f + ',line=' + (i + 1) + '::non-ASCII character. Write it as a \\uXXXX escape: ' + line.slice(0, 80)); bad++; }
    else if (MOJIBAKE.test(line)) { console.error('::error file=' + f + ',line=' + (i + 1) + '::garbled characters: ' + line.slice(0, 80)); bad++; }
  });
});
if (bad) { console.error(bad + ' encoding problem(s).'); process.exit(1); }
console.log('Encoding OK: ' + files.length + ' file(s)' + (ascii ? ' (pure ASCII)' : ''));
