// ---------------------------------------------------------------------------
// vbalang: VBA for JavaScript
// ---------------------------------------------------------------------------
// Read a macro project out of an Office file, parse it, run it, and write edited source back.
// Nothing here touches a spreadsheet: the host supplies its own object model through `globals`,
// which is what keeps the language and the application it drives separable.

// --- the container: a compound file, and the MS-OVBA stream compression --------
export { isCfb, readCfb, type CfbEntry, type CfbFile } from "./cfb";
export { writeCfb } from "./cfb-write";
export { compressOvba } from "./ovba-compress";

// --- the project: modules and their source ------------------------------------
export { decompressOvba, readVbaProject, subNames, type VbaModule, type VbaProject } from "./project";
export { setModuleSource, VbaWriteError } from "./write";

// --- the language --------------------------------------------------------------
export { lex, KEYWORDS, VbaSyntaxError, type Token, type TokenKind } from "./lex";
export type { Arg, Expr, Module, Procedure, Stmt, VarDecl } from "./ast";
export { parseExpression, parseModule } from "./parse";

// --- values and coercion --------------------------------------------------------
export {
  compare, EMPTY, isNull, isObject, like, NOTHING, NULL, numToVbaString, scalarOf, toBool, toNumber,
  toStr, typeName, VbaArray, VbaError,
  type VbaObject, type VbaScalar, type VbaValue,
} from "./value";

// --- running ---------------------------------------------------------------------
export { runMacro, VbaInterpreter, type RunOptions, type RunResult } from "./run";
export { builtins, type BuiltinCtx } from "./builtins";
