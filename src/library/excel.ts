import { action, createLibrary, defineAction, defineComponent, defineFunction, steps } from "@openuidev/lang-core";
import type { PromptOptions } from "@openuidev/lang-core";
import { reactive } from "@openuidev/lang-core/runtime";
import { z } from "zod/v4";

const anyList = z.array(z.any());

const CopyToClipboard = defineAction({
  name: "CopyToClipboard",
  description: "Copies text to the clipboard",
  params: z.object({ text: z.string() }),
});

const Upper = defineFunction({
  name: "Upper",
  description: "The text in upper case",
  params: z.object({ text: z.string() }),
  returns: z.string(),
  fn: ({ text }) => String(text ?? "").toUpperCase(),
});

const Stack = defineComponent({
  name: "Stack",
  description: "Lays out children in a column or a row",
  props: z.object({
    children: anyList,
    direction: z.enum(["row", "column"]).optional(),
  }),
  component: null,
});

const Card = defineComponent({
  name: "Card",
  description: "A titled container",
  props: z.object({
    title: z.string(),
    children: anyList.optional(),
  }),
  component: null,
});

const Text = defineComponent({
  name: "Text",
  description: "A run of text",
  props: z.object({
    text: z.string(),
    variant: z.enum(["body", "heading"]).optional(),
  }),
  component: null,
});

const Tag = defineComponent({
  name: "Tag",
  description: "A small colored label",
  props: z.object({
    text: z.string(),
    color: z.enum(["gray", "green", "red"]).optional(),
  }),
  component: null,
});

const Metric = defineComponent({
  name: "Metric",
  description: "A labeled number",
  props: z.object({
    label: z.string(),
    value: z.number(),
  }),
  component: null,
});

const Button = defineComponent({
  name: "Button",
  description: "A clickable button",
  props: z.object({
    label: z.string(),
    action: action().optional(),
    variant: z.enum(["primary", "secondary"]).optional(),
    share: z.union([CopyToClipboard.ref, steps.OpenUrl.ref]).optional(),
  }),
  component: null,
});

const Form = defineComponent({
  name: "Form",
  description: "Groups its inputs under a form name",
  props: z.object({
    name: z.string(),
    children: anyList,
  }),
  component: null,
});

const Input = defineComponent({
  name: "Input",
  description: "A text field",
  props: z.object({
    name: z.string(),
    placeholder: z.string().optional(),
    value: reactive(z.string().optional()),
    rules: z.record(z.string(), z.any()).optional(),
  }),
  component: null,
});

const SelectItem = defineComponent({
  name: "SelectItem",
  description: "One option of a Select",
  props: z.object({
    value: z.string(),
    label: z.string(),
  }),
  component: null,
});

const Select = defineComponent({
  name: "Select",
  description: "A dropdown",
  props: z.object({
    name: z.string(),
    items: anyList,
    value: reactive(z.string().optional()),
  }),
  component: null,
});

const Col = defineComponent({
  name: "Col",
  description: "One table column: a header and its cell values",
  props: z.object({
    label: z.string(),
    data: anyList.optional(),
  }),
  component: null,
});

const Table = defineComponent({
  name: "Table",
  description: "A table built from columns",
  props: z.object({
    columns: anyList,
  }),
  component: null,
});

const Chart = defineComponent({
  name: "Chart",
  description: "An Excel chart. series is a list of { name, values }",
  props: z.object({
    type: z.enum(["bar", "column", "line", "area", "pie", "donut"]),
    title: z.string(),
    labels: z.array(z.union([z.string(), z.number()])),
    series: z.array(z.object({ name: z.string(), values: z.array(z.number()) })),
  }),
  component: null,
});

const Sheet = defineComponent({
  name: "Sheet",
  description: "The worksheet page: a title and the components under it",
  props: z.object({
    title: z.string(),
    children: anyList,
  }),
  component: null,
});

/** Fixture components in library.json order, then Chart, with Sheet as the root. */
export const excelLibrary = createLibrary({
  id: "excel",
  root: "Sheet",
  components: [
    Stack,
    Card,
    Text,
    Tag,
    Metric,
    Button,
    Form,
    Input,
    Select,
    SelectItem,
    Table,
    Col,
    Chart,
    Sheet,
  ],
  functions: [Upper],
  actions: [CopyToClipboard],
  componentGroups: [
    { name: "Page", components: ["Sheet", "Stack", "Card", "Form"] },
    { name: "Content", components: ["Text", "Tag", "Metric", "Table", "Col", "Chart"] },
    { name: "Controls", components: ["Button", "Input", "Select", "SelectItem"] },
  ],
});

const tool = (
  name: string,
  description: string,
  input: Record<string, unknown>,
  output: Record<string, unknown>,
) => ({
  name,
  description,
  inputSchema: { type: "object", properties: input },
  outputSchema: { type: "object", properties: output },
});

export const excelPromptOptions: PromptOptions = {
  preamble:
    "You write OpenUI Lang for a Microsoft Excel add-in. The page is drawn on the worksheet as cells, merged ranges, number formats, Excel Tables, charts, data validation, and formulas. Do not write HTML.",
  additionalRules: [
    'The entry is root = Sheet(title, children).',
    'Stack lays children out down the sheet. Pass "row" to place them across a reserved column band.',
    "Bind Input value and Select value to a $variable.",
    "Chart type is bar, column, line, area, pie, or donut. series entries are { name, values }.",
    "A Table is Col(label, data) columns. Numeric columns get a totals row.",
    "Use operators and @Sum @Avg @Min @Max @Round @Abs @Floor @Ceil for numbers that should remain Excel formulas.",
  ],
  examples: [
    [
      'root = Sheet("Pipeline", [kpis])',
      'kpis = Stack([open, won], "row")',
      'open = Metric("Open", 12)',
      'won = Metric("Won", 5)',
    ].join("\n"),
  ],
  toolExamples: [
    [
      '$region = "All"',
      'root = Sheet("Sales", [filter, table])',
      'filter = Select("region", [SelectItem("All", "All"), SelectItem("West", "West")], $region)',
      'data = Query("sales", { region: $region }, { rows: [] })',
      'table = Table([Col("Rep", data.rows.rep), Col("Amount", data.rows.amount)])',
    ].join("\n"),
  ],
  tools: [
    tool(
      "sales",
      "Demo sales rows. Pass region All or a region name.",
      { region: { type: "string" } },
      { rows: { type: "array" } },
    ),
    tool(
      "metrics",
      "Demo SaaS metrics for a period such as 30d or 90d.",
      { period: { type: "string" } },
      { mrr: { type: "number" }, months: { type: "array" } },
    ),
    tool(
      "read_range",
      "Read values from a range on the user's workbook, for example Sheet1!A1:C10.",
      { address: { type: "string" } },
      { address: { type: "string" }, values: { type: "array" } },
    ),
    tool(
      "save_budget",
      "Store the budget inputs from the planner demo.",
      { headcount: { type: "number" }, spend: { type: "number" }, cash: { type: "number" } },
      { ok: { type: "boolean" } },
    ),
  ],
  editMode: true,
  bindings: true,
  builtinFunctions: true,
  toolCalls: true,
};
