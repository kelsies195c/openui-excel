import { existsSync, readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import {
  createLibrary,
  defineComponent,
  markReactive,
  type Library,
  type LibraryJSONSchema,
} from "@openuidev/lang-core";
import * as z from "zod/v4";

type Dict = Record<string, unknown>;
type Call = { description?: string; params: { properties?: Dict } };

export interface FixtureSpec {
  root: string;
  schema: LibraryJSONSchema & {
    $defs: Record<string, { properties?: Dict }>;
    functions?: Record<string, Call>;
    actions?: Record<string, Call>;
  };
  components: Record<string, { signature: string; description: string }>;
}

/** Spec fixtures live beside this repo, or wherever OPENUI_FIXTURES points. */
export function fixturesDir(): string {
  const candidates = [
    process.env.OPENUI_FIXTURES,
    resolve("spec/fixtures/1.0"),
    resolve("../vendor/openui/spec/fixtures/1.0"),
  ].filter((dir): dir is string => Boolean(dir));
  for (const dir of candidates) {
    if (existsSync(join(dir, "library.json"))) return dir;
  }
  throw new Error(
    "OpenUI fixtures not found. Set OPENUI_FIXTURES to spec/fixtures/1.0.",
  );
}

export function loadFixtureSpec(): FixtureSpec {
  return JSON.parse(readFileSync(join(fixturesDir(), "library.json"), "utf8")) as FixtureSpec;
}

/**
 * The fixture library lang-core parses with. Same construction as the reference
 * conformance runner: prop order from library.json, reactive marks from `$binding`.
 */
export function createFixtureLibrary(spec: FixtureSpec): Library {
  const schema = spec.schema;
  const library = createLibrary({
    components: Object.entries(spec.components).map(([name, { signature, description }]) => {
      const bindable = new Set([...signature.matchAll(/(\w+)\??: \$binding</g)].map((m) => m[1]));
      const props = Object.keys(schema.$defs[name]?.properties ?? {}).map((key) => {
        const field = z.any();
        if (bindable.has(key)) markReactive(field);
        return [key, field];
      });
      return defineComponent({
        name,
        description,
        props: z.object(Object.fromEntries(props)),
        component: null,
      });
    }),
    root: spec.root,
  });
  return { ...library, toJSONSchema: () => schema };
}
