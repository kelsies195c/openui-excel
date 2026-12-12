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
  description: "A labeled number. The optional delta is the change, drawn as a trend under the value",
  props: z.object({
    label: z.string(),
    value: z.number(),
    delta: z.number().optional(),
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
    "Output OpenUI Lang only. No markdown fences, no XML, and no commentary. The first character is the start of the program.",
    "The first statement is root = Sheet(title, children). Then one statement per line, so the sheet can fill in while you stream.",
    'A row of metrics, inputs, or charts is Stack([a, b, c], "row"). The default Stack direction is a column.',
    "Bind every Input and Select to a $variable: Input(name, placeholder, $var) and Select(name, [SelectItem(value, label), ...], $var).",
    "Chart type is bar, column, line, area, pie, or donut. series entries are { name, values }.",
    "A Table is Table([Col(label, values), ...]). Numeric columns get a totals row.",
    'There is no @Range and there are no list comprehensions. A series over periods is @Each([0, 1, 2, 3, 4, 5], "i", expression using i), with the numbers written out. Labels are a list of strings written out. Every name you use must be defined by its own statement, and every statement must be reachable from root.',
    'There is no group-by. To total by category, write the category names from the sample as a list and use @Each(["A", "B"], "c", @Sum(@Filter(data.rows, "field", "==", c).amount)). A Chart has exactly one series per measure: [{ name, values }], where values is a list of numbers, and labels is a list of the same length.',
    "Use operators and @Sum @Avg @Min @Max @Round @Abs @Floor @Ceil for numbers that should remain Excel formulas.",
    "Prefer Query(...) over copied numbers when a tool can supply the data.",
    "When the user selected a range, call Query(\"read_range\", { address: \"Sheet!A1:B2\" }, { rows: [] }) and derive every number with @Sum, @Count, @Avg, @Filter, or @Each on data.rows. Never paste the sample into the program.",
    "When the user message includes an existing program and asks for changed statements only, return just those statements. Do not repeat unchanged statements, and do not start over with root unless root itself changes.",
  ],
  examples: [
    [
      "$headcount = 8",
      "$spend = 42000",
      "$cash = 504000",
      'root = Sheet("Budget planner", [inputs, summary, chart])',
      'inputs = Stack([hc, sp, cashIn], "row")',
      'hc = Input("headcount", "Headcount", $headcount)',
      'sp = Input("spend", "Monthly spend", $spend)',
      'cashIn = Input("cash", "Cash on hand", $cash)',
      'summary = Stack([runway, payroll], "row")',
      'runway = Metric("Runway (months)", $cash / $spend)',
      'payroll = Metric("Payroll", $headcount * 6500)',
      'labels = ["Now", "M1", "M2"]',
      'chart = Chart("line", "Cash", labels, [{ name: "Cash", values: [$cash, $cash - $spend, $cash - $spend * 2] }])',
    ].join("\n"),
    [
      '$region = "All"',
      'root = Sheet("Sales", [filter, total, table, chart])',
      'filter = Select("region", [SelectItem("All", "All regions"), SelectItem("West", "West")], $region)',
      'data = Query("sales", { region: $region }, { rows: [] })',
      'shown = $region == "All" ? data.rows : @Filter(data.rows, "region", "==", $region)',
      'total = Metric("Sales", @Sum(shown.amount))',
      'table = Table([Col("Rep", shown.rep), Col("Amount", shown.amount)])',
      'chart = Chart("column", "Amount by rep", shown.rep, [{ name: "Amount", values: shown.amount }])',
    ].join("\n"),
    [
      "$cash = 120000",
      "$burn = 8000",
      'root = Sheet("Cash runway", [chart])',
      'values = @Each([0, 1, 2, 3, 4, 5], "i", $cash - $burn * i)',
      'chart = Chart("area", "Cash by month", ["M0", "M1", "M2", "M3", "M4", "M5"], [{ name: "Cash", values: values }])',
    ].join("\n"),
    [
      'root = Sheet("Orders", [total, table])',
      'data = Query("read_range", { address: "Data!A1:E41" }, { rows: [] })',
      'shown = @Filter(data.rows, "region", "==", "West")',
      'total = Metric("Revenue", @Sum(shown.revenue))',
      'table = Table([Col("Product", shown.product), Col("Revenue", shown.revenue)])',
    ].join("\n"),
    [
      'root = Sheet("By product", [chart])',
      'data = Query("read_range", { address: "Data!A1:E41" }, { rows: [] })',
      'sums = @Each(["Chair", "Desk", "Lamp"], "p", @Sum(@Filter(data.rows, "product", "==", p).revenue))',
      'chart = Chart("column", "Revenue by product", ["Chair", "Desk", "Lamp"], [{ name: "Revenue", values: sums }])',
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
      "Demo SaaS metrics for a period such as 30d or 90d. Returns mrr and months, and each month is { month, mrr }. There is no churn field; use a literal such as 0.024 for a churn metric.",
      { period: { type: "string" } },
      { mrr: { type: "number" }, months: { type: "array" } },
    ),
    tool(
      "read_range",
      "Read a header row and the rows under it. Pass an address such as Data!A1:E41. rows are objects keyed by the header text. Use @Sum, @Filter, and @Each on rows. Do not copy the values into the program.",
      { address: { type: "string" } },
      {
        address: { type: "string" },
        headers: { type: "array" },
        types: { type: "array" },
        rows: { type: "array" },
        values: { type: "array" },
      },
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
