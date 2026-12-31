# word-extractor-next

Read the text of Word files (.doc, .docx, .docm, .dotx, .dotm) in Node.js. No Word, no Office, no native code.

This is an updated fork of [word-extractor](https://github.com/morungos/node-word-extractor) by Stuart Watt, whose last release is from July 2021. You use it in the same way. The results are the same, except for the repairs below and in the [change log](CHANGELOG.md). The original author is not involved in this fork, so please report problems here.

It is not on npm yet. Install it from GitHub:

```
npm install github:neconeco0306/word-extractor-next#v1.1.0
```

```diff
-const WordExtractor = require("word-extractor");
+const WordExtractor = require("word-extractor-next");
```

To replace it also inside other packages, without changing them, add this to your `package.json`:

```json
"overrides": { "word-extractor": "github:neconeco0306/word-extractor-next#v1.1.0" }
```

## What is repaired since word-extractor 1.0.4

| File | word-extractor 1.0.4 | word-extractor-next |
|---|---|---|
| Long .docx in Japanese, Chinese, Korean, Russian... | `Угол��ная` | `Угольная` |
| .docm, .dotx, .dotm | no text | the text |
| .doc with some formatting | parts of the text are missing | the text |
| .doc with optional hyphens or some euro signs | `исследоваundefinedтельского` | `исследовательского` |
| .docx with furigana | `とうきょう東京` | `東京` |
| .docx with moved text | the text twice | once |
| Line breaks and tabs inside a table in a .docx | `17,54232,000` | `17,542` and `32,000` on two lines |
| Non-breaking hyphens | `5551234` | `555‑1234` |
| Some damaged files | can run for ever | an error |

## How it was tested

I ran both versions on 341 Word files: the test files of [Apache POI](https://github.com/apache/poi/tree/trunk/test-data/document) and of word-extractor. 307 results are the same. I looked at the other 34:

- 4 real .docx files had broken characters. They are right now.
- 7 .docm and .dotx files gave no body text. 6 of them are right now, and the body of the last one is almost empty.
- 1 .doc file had lost most of its text (about 1,100 characters, now 12,000).
- 5 .docx files had lost line breaks or tabs inside tables or text boxes, so that words and numbers ran together (`17,54232,000`).
- The others are hyphens, furigana, moved text, text that was marked as deleted by mistake, and clearer errors.

In the .docx test that I made, 10,000 Japanese characters gave 6 broken places, and 100,000 gave 56. Now it is 0.

The 179 tests of word-extractor still pass, without a change.

## What it does not do

- Word 95 and older files are refused, as before. They were 14 of the 341.
- Encrypted files are refused.
- It gives text, not formatting, images or page numbers.
- In a .docx file, the text of a shape that has no copy for old versions of Word is not read.
- There is no limit for the size of the text. Open files that you do not trust in a separate process.

## How to use it

```js
const WordExtractor = require("word-extractor-next");
const doc = await new WordExtractor().extract("file.doc");
console.log(doc.getBody());
```

### Methods

`WordExtractor#extract(<filename> | <Buffer> | <Uint8Array> | <ArrayBuffer>)`

Main method to open a Word file and retrieve the data. Returns a promise which
resolves to a `Document`. If a Buffer is passed instead of a filename, then
the buffer is used directly, instead of reading from the file system.

`Document#getBody()`

Retrieves the content text from a Word document. This will handle UNICODE
characters correctly, so if there are accented or non-Latin-1 characters
present in the document, they'll show as is in the returned string.

`Document#getFootnotes()`

Retrieves the footnote text from a Word document. This will handle UNICODE
characters correctly, so if there are accented or non-Latin-1 characters
present in the document, they'll show as is in the returned string.

`Document#getEndnotes()`

Retrieves the endnote text from a Word document. This will handle UNICODE
characters correctly, so if there are accented or non-Latin-1 characters
present in the document, they'll show as is in the returned string.

`Document#getHeaders(options?)`

Retrieves the header and footer text from a Word document. This will handle
UNICODE characters correctly, so if there are accented or non-Latin-1
characters present in the document, they'll show as is in the returned string.

Note that by default, `getHeaders()` returns one string, containing all 
headers and footers. This is compatible with previous versions. If you want
to separate headers and footers, use `getHeaders({includeFooters: false})`, 
to return only the headers, and the new method `getFooters()` (from version 1.0.1)
to return the footers separately.

`Document#getFooters()`

From version 1.0.1. Retrieves the footer text from a Word document. This will handle
UNICODE characters correctly, so if there are accented or non-Latin-1
characters present in the document, they'll show as is in the returned string.

`Document#getAnnotations()`

Retrieves the comment bubble text from a Word document. This will handle
UNICODE characters correctly, so if there are accented or non-Latin-1
characters present in the document, they'll show as is in the returned string.

`Document#getTextboxes(options?)`

Retrieves the textbox contenttext from a Word document. This will handle
UNICODE characters correctly, so if there are accented or non-Latin-1
characters present in the document, they'll show as is in the returned string.

Note that by default, `getTextboxes()` returns one string, containing all 
textbox content from both main document and the headers and footers. You 
can control what gets included by using the options `includeHeadersAndFooters`
(which defaults to true) and `includeBody` (also defaults to true). So, 
as an example, if you only want the body text box content, use: 
`doc.getTextboxes({includeHeadersAndFooters: false})`.

### License

MIT. Copyright (c) 2016-2021 Stuart Watt, who wrote word-extractor. Parts by Chris Geiersbach, Dmitri and the other contributors to word-extractor. See [LICENSE](LICENSE).

I made these changes with an AI assistant (Claude Code), and checked them on the files above.
