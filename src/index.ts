// ---------------------------------------------------------------------------
// vbalang: VBA for JavaScript
// ---------------------------------------------------------------------------
// Read a macro project out of an Office file, parse it, run it, and write edited source back.
// Nothing here touches a spreadsheet: the host supplies its own object model through `globals`,
// which is what keeps the language and the application it drives separable.

// --- the container: a compound file, and the MS-OVBA stream compression --------
export { isCfb, readCfb, type CfbEntry, type CfbFile } from "./cfb.js";
export { writeCfb } from "./cfb-write.js";
export { compressOvba } from "./ovba-compress.js";

// --- the project: modules and their source ------------------------------------
export { decompressOvba, readVbaProject, subNames, type VbaModule, type VbaProject } from "./project.js";
export { isSigned, setModuleSource, VbaWriteError } from "./write.js";

// --- the language --------------------------------------------------------------
export { lex, KEYWORDS, VbaSyntaxError, type Token, type TokenKind } from "./lex.js";
export type { Arg, Expr, Module, Procedure, Stmt, VarDecl } from "./ast.js";
export { parseExpression, parseModule } from "./parse.js";

// --- values and coercion --------------------------------------------------------
export {
  compare, EMPTY, isLazyGlobal, isNull, isObject, like, NOTHING, NULL, numToVbaString, scalarOf,
  toBool, toNumber, toStr, typeName, VbaArray, VbaError,
  type LazyGlobal, type VbaObject, type VbaScalar, type VbaValue,
} from "./value.js";

// --- running ---------------------------------------------------------------------
export { runMacro, VbaInterpreter, type RunOptions, type RunResult } from "./run.js";
export { builtins, type BuiltinCtx } from "./builtins.js";
