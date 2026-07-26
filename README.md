# vbalang

VBA for JavaScript. Read the macro project out of an Office file, parse it, run it against an
object model you supply, and write edited source back. Runs in a browser, reaches nothing outside
the page, and needs no Microsoft binaries.

Extracted from [sheetedit](https://github.com/hikashop-nicolas/sheetedit), which uses it to run
the macros in a `.xlsm`.

## What it does

| | |
|---|---|
| **Container** | MS-CFB compound files, read and write. MS-OVBA stream compression, both directions. |
| **Project** | The `dir` stream, module streams, code pages: a module's source comes out whole. |
| **Language** | Hand-written lexer and recursive-descent parser over the constructs real macros use. |
| **Runtime** | A tree-walking interpreter with VBA's own coercion rules, ~70 built-ins, `On Error`, and a step budget. |
| **Writing** | Replace one module's source inside an existing project, verified by reading it back. |

The **object model is yours**. `vbalang` knows nothing about spreadsheets: a host passes its own
objects in through `globals`, and the interpreter only ever talks to the `VbaObject` interface.
That is what lets the language half be tested with no application behind it at all.

## Guiding rule: refuse rather than approximate

A macro that half-runs is worse than one that does not run. Anything unmodelled **stops the run
with an error naming what was missing**, rather than evaluating to `Empty` and carrying on. Silently
no-oping a call would leave a document in a state its author never intended, and the user would
then save it.

## Use

```js
import { readVbaProject, parseModule, VbaInterpreter } from "vbalang";

const project = readVbaProject(vbaProjectBin);          // the bytes of xl/vbaProject.bin
const module = project.modules.find((m) => m.name === "Module1");

const interp = new VbaInterpreter(parseModule(module.source, module.name), {
  globals: new Map([["MYAPP", myObjectModel]]),         // whatever your host provides
  maxSteps: 2_000_000,                                  // a runaway loop cannot hang the tab
  output: (text) => console.log(text),                  // MsgBox and Debug.Print land here
});
const { messages, value } = interp.run("DoTheThing");
```

An object your macros can talk to implements one small interface:

```ts
interface VbaObject {
  readonly typeName: string;
  get(name: string, args: VbaValue[], argNames?: (string | undefined)[]): VbaValue;
  set?(name: string, args: VbaValue[], value: VbaValue, argNames?: (string | undefined)[]): void;
  enumerate?(): VbaValue[];      // what For Each walks
  defaultValue?(): VbaValue;     // what it stands for where a value is wanted
}
```

Writing edited source back:

```js
import { setModuleSource } from "vbalang";
const updated = setModuleSource(vbaProjectBin, "Module1", newSource);
```

`setModuleSource` reads its own output back before returning it, and throws rather than hand over
a project it cannot itself parse.

**A digitally signed project is refused.** Its signature is a hash over the very source being
replaced, so any rewrite invalidates it, and there is no key here to re-sign with. Carrying the
signature across would leave a file that reports itself as tampered with; emptying or removing it
would be guessing at what Office does next. `isSigned(bin)` reports it so a host can say so first.
Reading and running a signed project's macros is unaffected.

## What VBA actually does, which is the point

The coercion rules are where a naive implementation quietly goes wrong, so they are pinned by test:

- `True` is **-1** once it reaches arithmetic, not 1.
- `Empty` is `0` and `""` at the same time; `Null` is neither, and propagates through every
  operator except `&`.
- `+` concatenates only when **both** sides are strings, and adds otherwise. That is why `&` exists.
- `\` and `Mod` truncate both operands **before** dividing.
- `Round` is half-to-even.
- Blanks sort last whichever direction a comparison runs.

## Clean room

Built from the published Microsoft Open Specifications: **[MS-CFB]** for the container,
**[MS-OVBA]** for the compression and the project layout, **[MS-VBAL]** for the language. No Office
binary was decompiled, and no code was taken from a GPL or AGPL project.

## Fixtures

The `.xlsm` files under `src/fixtures/` are Apache POI test data (Apache-2.0); their provenance is
recorded in `src/fixtures/README.md`. They are real files written by real copies of Excel, in two
different code pages, which is the only way the container work could be checked honestly.

## A host property, not a host handle

`ActiveSheet` is a **property**: `Set ws = ActiveSheet` captures the sheet that was active then,
and a later Activate must not drag `ws` along with it. A plain entry in `globals` cannot say that,
since the same object comes back every time, so a global may instead be a thunk that is read fresh
on every evaluation:

```js
globals.set("ACTIVESHEET", { lazy: () => new WorksheetObject(host, host.activeSheet) });
```

## Asking the user something

`MsgBox "done"` is collected and handed back with the run. `MsgBox("delete it?", vbYesNo)` is a
different thing: the macro branches on the answer, and that branch is usually the destructive one.
Without an `ask` option the run **stops** rather than picking a reply, since a host answering for
the user is how a macro ends up deleting something nobody agreed to.

```js
new VbaInterpreter(module, {
  ask: (prompt, buttons) => (confirm(prompt) ? 6 : 7),  // vbYes / vbNo
});
```

## Not implemented

Classes (`New`), `InputBox`, and anything reaching outside the page: files, the network, `Shell`,
`CreateObject`. None of those surfaces exists in a browser, so they take the refusal path rather
than pretending.

## Licence

MIT.
