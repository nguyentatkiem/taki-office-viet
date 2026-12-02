declare module "katex" {
  interface KatexOptions {
    displayMode?: boolean;
    output?: "html" | "mathml" | "htmlAndMathml";
    throwOnError?: boolean;
    strict?: boolean | "ignore" | "warn" | "error";
    trust?: boolean;
    maxExpand?: number;
    maxSize?: number;
  }
  const katex: { renderToString(tex: string, opts?: KatexOptions): string };
  export default katex;
}
