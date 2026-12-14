import type { EvaluationContext, Library } from "@openuidev/lang-core";
import type { LibraryKind } from "../render/layout";
import { excelLibrary, runtimeFunctions } from "./excel";
import { openuiLibrary } from "./openui";

/** A component set the session can parse, evaluate and draw. */
export interface RendererLibrary {
  /** Which painters draw it. */
  kind: LibraryKind;
  library: Library;
  /** `@` functions beyond lang-core's builtins, with their implementations. */
  functions?: EvaluationContext["functions"];
}

/** The add-in's own components: the spec's test components plus Chart and Sheet, and @Pow, @Pmt, @Distinct, @Upper. */
export const excelRenderer: RendererLibrary = { kind: "excel", library: excelLibrary, functions: runtimeFunctions };

/** The OpenUI default library, 82 components, as @openuidev/react-ui 0.20.3 defines them. */
export const openuiRenderer: RendererLibrary = { kind: "openui", library: openuiLibrary };
