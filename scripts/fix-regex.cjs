/**
 * Fix script: repairs the broken regex patterns left by transform.cjs
 * (template literal ate the backslashes)
 */
const fs = require('fs');
const path = require('path');
const filePath = path.join(__dirname, '..', 'src', 'procesarNomina.js');

let src = fs.readFileSync(filePath, 'utf8');

// Fix pattern: /<c...r="([A-Z]+)d+"[^>]*>[sS]*?<\/c>/g or similar broken versions
// These appear in setCellNumberStr, setCellFormulaStr, clearDataCellsStr

// The broken pattern has:
//   \b → literal backspace (0x08) or just missing
//   \d → d
//   [\s\S] → [sS]
//   <\/c> → </c> (which breaks the regex literal by ending it prematurely)

// We use a regex on the source to find and replace the broken patterns:

// Fix 1 & 2: in setCellNumberStr and setCellFormulaStr
// Match the broken: rowStr.replace(/<c<BS>[^>]*<BS>r="([A-Z]+)d+"[^>]*>[sS]*?</c>/g
// Replace with: rowStr.replace(/<c\b[^>]*\br="([A-Z]+)\d+"[^>]*>[\s\S]*?<\/c>/g
const brokenCellPattern = /rowStr\.replace\(\/(<c[\x00-\x1f]*)(\[^>\]\*)([\x00-\x1f]*)r="(\(\[A-Z\]\+\))d\+"(\[^>\]\*>)\[sS\]\*\?<\/c>\/g/g;

// Let's use a simpler approach: find by unique surrounding context
// The broken line in setCellNumberStr/setCellFormulaStr
const brokenLine1 = /let result = rowStr\.replace\(\/[^/]*\[sS\]\*\?<\/c>\/g, function\(match, col\) \{/g;
src = src.replace(brokenLine1, 
  'let result = rowStr.replace(/<c\\b[^>]*\\br="([A-Z]+)\\d+"[^>]*>[\\s\\S]*?<\\/c>/g, function(match, col) {');

console.log('Fix 1 (setCellNumberStr/FormulaStr broken pattern) done');

// Fix 3: clearDataCellsStr
const brokenLine3 = /rowStr\.replace\(\/[^/]*\[sS\]\*\?<\/c>\/g, function\(match, attrs, col, content\) \{/g;
src = src.replace(brokenLine3,
  'rowStr.replace(/<c\\b([^>]*\\br="([A-Z]+)\\d+"[^>]*)>([\\s\\S]*?)<\\/c>/g, function(match, attrs, col, content) {');

console.log('Fix 3 (clearDataCellsStr broken pattern) done');

// Also fix: result.replace('<\/row>', ...) - in single-quoted strings \/  = / so this is fine as-is
// The '<\/c>' and '<\/v>' in string literals are also fine (\/  = /)
// The new RegExp patterns: '<row\\b...' and '<c\\b...' - these look correct already

// Verify the patterns are not still broken
if (src.includes('[sS]*?')) {
  console.error('WARNING: [sS]*? still found - pattern not fully fixed!');
} else {
  console.log('All [sS] patterns fixed.');
}

fs.writeFileSync(filePath, src, 'utf8');
console.log('Fix script done. File saved.');
