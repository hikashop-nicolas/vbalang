import { describe, expect, it } from "vitest";
import * as vbalang from "./index.js";

// The package's public surface. A consumer imports from here and nowhere else, so anything a host
// genuinely needs has to be exported, and the check that it is belongs in the library.

describe("the public API", () => {
  it("exports everything a host needs to read, parse, run and write", () => {
    for (const name of [
      "isCfb", "readCfb", "writeCfb", "compressOvba", "decompressOvba",
      "readVbaProject", "subNames", "setModuleSource", "VbaWriteError",
      "lex", "VbaSyntaxError", "parseModule", "parseExpression",
      "VbaArray", "VbaError", "EMPTY", "NULL", "NOTHING", "toNumber", "toStr", "toBool", "typeName",
      "VbaInterpreter", "runMacro", "builtins",
    ]) {
      expect(vbalang, name).toHaveProperty(name);
    }
  });

  it("runs a macro end to end against a host object, through the public entry point alone", () => {
    const written: string[] = [];
    const app: vbalang.VbaObject = {
      typeName: "App",
      get: (name, args) => { written.push(`${name}(${args.map(String).join(",")})`); return vbalang.EMPTY; },
    };
    const out = vbalang.runMacro(
      vbalang.parseModule('Sub Go()\n  Dim i\n  For i = 1 To 3\n    App.Log i * 2\n  Next i\nEnd Sub'),
      "Go",
      { globals: new Map([["APP", app]]) },
    );
    expect(out.messages).toEqual([]);
    expect(written).toEqual(["Log(2)", "Log(4)", "Log(6)"]);
  });

  it("refuses what it does not model, naming it", () => {
    expect(() => vbalang.runMacro(vbalang.parseModule('Sub Go()\n  Shell "rm -rf /"\nEnd Sub'), "Go"))
      .toThrow(/Shell/);
  });
});
