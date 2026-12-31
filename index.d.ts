declare class WordExtractor {
  /** Read a .doc, .docx, .docm, .dotx or .dotm file, from a file name or from its content (a Buffer is a Uint8Array). */
  extract(source: string | Uint8Array | ArrayBuffer): Promise<WordExtractor.Document>;
}

declare namespace WordExtractor {
  interface Options {
    /** false: keep curly quotes, dashes and wide spaces. By default they become plain ones. */
    filterUnicode?: boolean;
  }
  interface Document {
    getBody(options?: Options): string;
    getFootnotes(options?: Options): string;
    getEndnotes(options?: Options): string;
    getHeaders(options?: Options & { includeFooters?: boolean }): string;
    getFooters(options?: Options): string;
    getAnnotations(options?: Options): string;
    getTextboxes(options?: Options & { includeHeadersAndFooters?: boolean; includeBody?: boolean }): string;
  }
}

export = WordExtractor;
