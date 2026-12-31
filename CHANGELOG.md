# Change log

### 1.1.0 (word-extractor-next)

.docx files

 * Characters that take more than one byte no longer break at the 4,096-byte borders. See morungos/node-word-extractor#54
 * .docm, .dotx and .dotm files are read. Before, they gave an empty text and no error
 * Moved text is read once, not twice
 * Furigana and pinyin above a word are left out of the text
 * Non-breaking hyphens and `w:cr` line breaks are kept
 * Tabs and line breaks inside tables and text boxes are kept
 * The hidden data of fields is left out of the text
 * Footnotes that say `w:type="normal"` and CDATA text are read
 * Little-endian UTF-16 files are read
 * A file without a Word document inside gives an error, not an empty text

.doc files

 * Some formatting codes were taken for "deleted text", and the text was lost. Fixed in the original repository in 2024 by Dmitri, but not released
 * A euro sign and optional hyphens no longer become the word "undefined". See morungos/node-word-extractor#71
 * Non-breaking hyphens are kept
 * Encrypted files give an error, not garbage
 * Damaged files that point in a circle, or that say they are huge, give an error
 * A file with less text than it says gives the text that is there, not an empty text
 * Words with furigana that are stored as an EQ field are kept
 * A long field that never ends no longer takes minutes
 * Damaged bookmarks and paragraph styles, which are not used, no longer stop the reading
 * A read error is reported, and no longer waits for ever

Both

 * `extract()` takes a Uint8Array or an ArrayBuffer. See morungos/node-word-extractor#69
 * TypeScript types are included

### 1.0.4 / 26th July 2021

 * Fixed issue with missing content from LibreOffice files. See #40
 * Fixed order of entry reading from LibreOffice OOXML files. See #41
 
### 1.0.3 / 17th June 2021

 * Fixes issues with long attribute values (> 65k) in OO XML. See #37
 * Propogate errors from XML failures into promise rejections. See #38
 * Changed the XML parser dependency for maintenance and fixes. See #39
 
### 1.0.2 / 28th May 2021

 * Added a new method for reading textbox content. See #35
 
### 1.0.1 / 24th May 2021

 * Added separation between headers and footers. See #34
 
### 1.0.0 / 16th May 2021

 * Major refactoring of the OLE code to use promises internally
 * Added support for Open Office XML-based (.docx) Word files. See #1
 * Added support for reading direct from a Buffer. See #11
 * Removed event-stream dependency. See #19
 * Fixed an issue with not closing files properly. See #23
 * Corrected handling of extracting files with files. See #31
 * Corrected handling of extracting files with deleted text. See #32
 * Fixed issues with extracting multiple rows of table data. See #33 

This is a major release, and while there are no incompatible API changes, 
it seemed best to bump the version so as not to pick up updates automatically.
However, all old applications should not require any code changes to use
this version.

### 0.3.0 / 18th February 2019

 * Re-fixed the bad loop in the OLE code. See #15, #18
 * A few errors previously rejected as strings, they're now errors
 * Updated dependencies to safe versions. See #20


### 0.2.2 / 23rd January 2019

 * Fixed [the bad dependency on event-stream](https://github.com/dominictarr/event-stream/issues/116)


### 0.2.1 / 21st January 2019

 * Added a new getEndnotes method. See #16
 * Fixed a bad loop in the OLE code


### 0.2.0 / 31st October 3018

 * Removed coffeescript and mocha, now using jest and plain ES6
 * Removed partial work on .docx (for now)


### 0.1.4 / 25th March 2017

 * Fixed a documentation issue. `extract` returns a Promise. See #6
 * Corrected table cell delimiters to be tabs. See #9
 * Fixed an issue where replacements weren't being applied right. 


### 0.1.3 / 6th July 2016

 * Added the missing `lib` folder
 * Added a missing dependency to `package.json`


### 0.1.1 / 17th January 2016

 * Fixed a bug with text boundary calculations
 * Added endpoints `getHeaders`, `getFootnotes`, `getAnnotations`


### 0.1.0 / 14th January 2016

 * Initial release to npm
