import { createLibrary, defineAction, defineComponent, markReactive, type Library } from "@openuidev/lang-core";
import * as z from "zod/v4";

type Dict = Record<string, unknown>;

/** A library as JSON: what `library.toSpec()` returns, with the JSON schema inside. */
export interface SpecJSON {
  root: string;
  components: Record<string, { signature: string; description: string }>;
  componentGroups?: { name: string; components: string[]; notes?: string[] }[];
  schema: {
    $defs: Record<string, { properties?: Dict; required?: string[] }>;
    actions?: Record<string, { params: { properties?: Dict } }>;
    [key: string]: unknown;
  };
}

/** Props a signature marks `$binding<...>`: the ones a `$variable` can be bound to. */
export function bindableProps(signature: string): Set<string> {
  return new Set([...signature.matchAll(/(\w+)\??: \$binding</g)].map((match) => match[1]));
}

function shape(properties: Dict = {}, bindable = new Set<string>()) {
  return z.object(
    Object.fromEntries(
      Object.keys(properties).map((key) => {
        const field = z.any();
        if (bindable.has(key)) markReactive(field);
        return [key, field];
      }),
    ),
  );
}

/**
 * A lang-core Library built from a JSON spec, the way upstream's conformance runners build theirs:
 * prop names and order from the JSON schema, reactive marks from `$binding` in each signature.
 * `toSpec` and `toJSONSchema` return the spec itself, so prompts and parsing match the source library.
 */
export function libraryFromSpec(spec: SpecJSON, id: string): Library {
  const library = createLibrary({
    id,
    root: spec.root,
    components: Object.entries(spec.components).map(([name, { signature, description }]) =>
      defineComponent({
        name,
        description,
        props: shape(spec.schema.$defs[name]?.properties, bindableProps(signature)),
        component: null,
      }),
    ),
    actions: Object.entries(spec.schema.actions ?? {}).map(([name, action]) =>
      defineAction({ name, description: "", params: shape(action.params.properties) }),
    ) as never,
  });
  return {
    ...library,
    toSpec: () => spec as never,
    toJSONSchema: () => spec.schema as never,
  } as Library;
}
