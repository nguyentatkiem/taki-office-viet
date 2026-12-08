declare module "fast-formula-parser" {
  export interface CellRef { sheet?: string; row: number; col: number }
  export interface RangeRef { sheet?: string; from: { row: number; col: number }; to: { row: number; col: number } }
  export interface ParamObj { value: unknown; isArray?: boolean; isRangeRef?: boolean; isCellRef?: boolean }
  export class FormulaError extends Error {
    constructor(error: string, msg?: string, details?: unknown);
    readonly error: string;
    static DIV0: FormulaError;
    static NA: FormulaError;
    static NAME: FormulaError;
    static NULL: FormulaError;
    static NUM: FormulaError;
    static REF: FormulaError;
    static VALUE: FormulaError;
  }
  export interface ParserConfig {
    functions?: Record<string, (...args: ParamObj[]) => unknown>;
    functionsNeedContext?: Record<string, (ctx: unknown, ...args: ParamObj[]) => unknown>;
    onVariable?: (name: string, sheet: string) => CellRef | RangeRef | null;
    onCell?: (ref: CellRef) => unknown;
    onRange?: (ref: RangeRef) => unknown[][];
  }
  export class DepParser {
    constructor(config?: { onVariable?: (name: string, sheet: string) => CellRef | RangeRef | null });
    parse(formula: string, position: { row: number; col: number; sheet: string }): Array<CellRef | RangeRef>;
  }
  export default class FormulaParser {
    constructor(config?: ParserConfig);
    parse(formula: string, position: { row: number; col: number; sheet: string }, allowReturnArray?: boolean): unknown;
    static FormulaError: typeof FormulaError;
    static MAX_ROW: number;
    static MAX_COLUMN: number;
    static DepParser: typeof DepParser;
  }
}
declare module "fast-formula-parser/formulas/functions/reference" {
  const ReferenceFunctions: { INDEX: (ctx: unknown, ranges: unknown, ...rest: unknown[]) => unknown };
  export default ReferenceFunctions;
}
