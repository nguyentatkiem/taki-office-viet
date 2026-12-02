declare module "*?raw" {
  const text: string;
  export default text;
}
interface ImportMeta {
  glob<T = unknown>(pattern: string, opts?: { query?: string; import?: string; eager?: boolean }): Record<string, () => Promise<T>>;
}
