declare module 'word-extractor' {
  interface IWordExtractOptions {
    readonly filterUnicode?: boolean
    readonly includeFooters?: boolean
  }

  interface IWordDocument {
    getBody(options?: IWordExtractOptions): string
    getFootnotes(options?: IWordExtractOptions): string
    getEndnotes(options?: IWordExtractOptions): string
    getHeaders(options?: IWordExtractOptions): string
    getFooters(options?: IWordExtractOptions): string
    getAnnotations(options?: IWordExtractOptions): string
  }

  export default class WordExtractor {
    public extract(source: string | Buffer): Promise<IWordDocument>
  }
}
