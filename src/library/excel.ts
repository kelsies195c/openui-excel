import { action, createLibrary, defineComponent, defineFunction, generateSystemPrompt, steps } from "@openuidev/lang-core";
import type { EvaluationContext, PromptOptions } from "@openuidev/lang-core";
import { reactive } from "@openuidev/lang-core/runtime";
import { z } from "zod/v4";

const anyList = z.array(z.any());

const Upper = defineFunction({
  name: "Upper",
  description: "The text in upper case",
  params: z.object({ text: z.string() }),
  returns: z.string(),
  fn: ({ text }) => String(text ?? "").toUpperCase(),
});

const Pow = defineFunction({
  name: "Pow",
  description: "base raised to the power exponent, e.g. @Pow(1 + $rate, 12). Stays an Excel POWER formula",
  params: z.object({ base: z.number(), exponent: z.number() }),
  returns: z.number(),
  fn: ({ base, exponent }) => Math.pow(base, exponent),
});

/** The level payment that pays off `principal` over `periods` at `rate` per period. */
export function payment(rate: number, periods: number, principal: number): number {
  if (!Number.isFinite(rate) || !Number.isFinite(periods) || periods <= 0) return 0;
  if (rate === 0) return principal / periods;
  return (principal * rate) / (1 - Math.pow(1 + rate, -periods));
}

const Pmt = defineFunction({
  name: "Pmt",
  description:
    "Loan payment per period, as a positive number: rate is per period (annual % / 100 / 12 for monthly), periods is the number of payments. Stays an Excel PMT formula",
  params: z.object({ rate: z.number(), periods: z.number(), principal: z.number() }),
  returns: z.number(),
  fn: ({ rate, periods, principal }) => payment(rate, periods, principal),
});

const Distinct = defineFunction({
  name: "Distinct",
  description:
    "The distinct values of a list, in first-seen order. @Distinct(data.rows.region) lists every region once, for group totals and dropdowns",
  params: z.object({ values: z.array(z.any()) }),
  returns: z.array(z.any()),
  fn: ({ values }) => {
    const seen = new Set<string>();
    const out: unknown[] = [];
    for (const value of values ?? []) {
      const key = JSON.stringify(value);
      if (value == null || value === "" || seen.has(key)) continue;
      seen.add(key);
      out.push(value);
    }
    return out;
  },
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
    share: steps.OpenUrl.ref.optional(),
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
  functions: [Upper, Pow, Pmt, Distinct],
  componentGroups: [
    { name: "Page", components: ["Sheet", "Stack", "Card", "Form"] },
    { name: "Content", components: ["Text", "Tag", "Metric", "Table", "Col", "Chart"] },
    { name: "Controls", components: ["Button", "Input", "Select", "SelectItem"] },
  ],
});

/** The library functions as lang-core's evaluator wants them: the JSON schema entry plus `fn`. */
export const runtimeFunctions: NonNullable<EvaluationContext["functions"]> = (() => {
  const schema = excelLibrary.toJSONSchema() as { functions?: Record<string, object> };
  const defined = excelLibrary.functions ?? {};
  return Object.fromEntries(
    Object.entries(schema.functions ?? {}).map(([name, entry]) => [name, { ...entry, fn: defined[name].fn }]),
  ) as NonNullable<EvaluationContext["functions"]>;
})();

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

const preamble =
  "You write OpenUI Lang for a Microsoft Excel add-in. The page is drawn on the worksheet as cells, merged ranges, number formats, Excel Tables, charts, data validation, and formulas. Do not write HTML.";

const sharedRules = [
  "Output OpenUI Lang only. No markdown fences, no XML, and no commentary. The first character is the start of the program.",
  "The first statement is root = Sheet(title, children). Then one statement per line, so the sheet can fill in while you stream.",
  'A row of metrics, inputs, buttons, or charts is Stack([a, b, c], "row"). The default Stack direction is a column. Two charts side by side are Stack([chartA, chartB], "row").',
  "Bind every Input and Select to a $variable: Input(name, placeholder, $var) and Select(name, [SelectItem(value, label), ...], $var). Give a number input a number default: $amount = 250000.",
  "$ marks only values a person changes (inputs, selects, button @Set). A computed value is a plain statement: left = $income - spent, then Metric(\"Left\", left). Never write $left for it.",
  "A grid (a board, a calendar, a seating plan) is a Table whose first Col labels the rows; every other Col is one grid column, its values listed top to bottom. Check the orientation: row 1 of the grid is the first value of every Col.",
  "To change one item of a list from a button, rebuild the list: @Set($list, @Each([0, 1, 2], \"i\", i == 1 ? $list[i] + 50 : $list[i])).",
  "Name inputs, metrics and columns in plain words: Input(\"Loan amount\", ...), Metric(\"Monthly payment\", ...), Col(\"Unit cost\", ...).",
  "Chart type is bar, column, line, area, pie, or donut. series is [{ name, values }] where values is a list of numbers and labels is a list of the same length.",
  "A Table is Table([Col(label, values), ...]). Every Col in one table has the same number of values. Number columns get a totals row when adding them up makes sense.",
  'There is no @Range, no list comprehension, no ^ operator, and no Math. Powers are @Pow(base, exponent). A loan payment is @Pmt(rate per period, number of periods, principal). A series over periods is @Each([0, 1, 2, 3, 4, 5], "i", expression using i), with the numbers written out.',
  'A derived column reads lists by index: onHand = [15, 20, 8] and reorder = [10, 15, 10] give Col("Reorder?", @Each([0, 1, 2], "i", onHand[i] < reorder[i] ? "Yes" : "No")).',
  "Every name you use must be defined by its own statement, and every statement must be reachable from root.",
  "Use operators and @Sum @Avg @Min @Max @Round @Abs @Floor @Ceil @Pow @Pmt for numbers that should remain Excel formulas.",
  'A Button runs @Set, @Reset, @OpenUrl or @ToAssistant. @ToAssistant("question") asks you about the sheet; the answer appears in the task pane.',
  "When the user message includes an existing program and asks for changed statements only, return just those statements. Do not repeat unchanged statements, and do not start over with root unless root itself changes.",
];

const freshRules = [
  ...sharedRules,
  "There is no data source here: no tools, no Query, no Mutation, no ranges. Write every value the sheet needs as a literal in the program: lists for tables and charts, $variables with defaults for inputs, numbers derived from them with operators.",
  "Use realistic, specific sample data (real-looking names, prices, dates), never placeholders such as A, B, Item 1 or 0.",
];

const dataRules = [
  ...sharedRules,
  'The user selected a range. Read it with data = Query("read_range", { address: "<the address you were given>" }, { rows: [] }) and derive every number with @Sum, @Count, @Avg, @Min, @Max, @Filter, or @Each on data.rows. Never paste the sample into the program.',
  'Field names are the column headers exactly as listed, case-sensitive: data.rows.revenue, @Filter(data.rows, "region", "==", "West").',
  "A Query is a plain statement, never $: data = Query(\"read_range\", { address: ... }, { rows: [] }), then data.rows.",
  'For a total per category, list the categories with @Distinct: labels = @Distinct(data.rows.product), then values = @Each(labels, "p", @Sum(@Filter(data.rows, "product", "==", p).revenue)). Never write the category names out by hand; @Distinct finds every one.',
  "A dropdown filter over a column: $region = \"All\", a Select with SelectItem(\"All\", \"All\") plus one SelectItem per value you were given, and shown = $region == \"All\" ? data.rows : @Filter(data.rows, \"region\", \"==\", $region). Chain a second filter through a new name: byRegion = ..., then shown = $product == \"All\" ? byRegion : @Filter(byRegion, \"product\", \"==\", $product). A statement never uses its own name.",
];

const freshExamples = [
  [
    'root = Sheet("Loan calculator", [inputs, kpis, chart])',
    "$amount = 250000",
    "$rate = 6.5",
    "$years = 30",
    'inputs = Stack([amountIn, rateIn, yearsIn], "row")',
    'amountIn = Input("Loan amount", "250000", $amount)',
    'rateIn = Input("Annual rate %", "6.5", $rate)',
    'yearsIn = Input("Years", "30", $years)',
    'kpis = Stack([monthly, interest, total], "row")',
    'monthly = Metric("Monthly payment", @Pmt($rate / 100 / 12, $years * 12, $amount))',
    'total = Metric("Total paid", @Pmt($rate / 100 / 12, $years * 12, $amount) * $years * 12)',
    'interest = Metric("Total interest", @Pmt($rate / 100 / 12, $years * 12, $amount) * $years * 12 - $amount)',
    'balance = @Each([0, 5, 10, 15, 20, 25, 30], "y", $amount * (@Pow(1 + $rate / 1200, $years * 12) - @Pow(1 + $rate / 1200, y * 12)) / (@Pow(1 + $rate / 1200, $years * 12) - 1))',
    'chart = Chart("area", "Balance by year", ["0", "5", "10", "15", "20", "25", "30"], [{ name: "Balance", values: balance }])',
  ].join("\n"),
  [
    'root = Sheet("Coffee shop inventory", [kpis, table, chart])',
    'items = ["Espresso beans", "Whole milk", "Oat milk", "Paper cups"]',
    "onHand = [18, 24, 6, 450]",
    "reorder = [10, 20, 10, 200]",
    "unitCost = [14.5, 1.1, 2.4, 0.09]",
    'kpis = Stack([value, low], "row")',
    'value = Metric("Stock value", @Sum(@Each([0, 1, 2, 3], "i", onHand[i] * unitCost[i])))',
    'low = Metric("Items to reorder", @Sum(@Each([0, 1, 2, 3], "i", onHand[i] < reorder[i] ? 1 : 0)))',
    'table = Table([Col("Item", items), Col("On hand", onHand), Col("Reorder level", reorder), Col("Unit cost $", unitCost), Col("Reorder?", @Each([0, 1, 2, 3], "i", onHand[i] < reorder[i] ? "Yes" : "No"))])',
    'chart = Chart("bar", "On hand vs reorder level", items, [{ name: "On hand", values: onHand }, { name: "Reorder level", values: reorder }])',
  ].join("\n"),
  [
    'root = Sheet("Reading tracker", [books, current, actions])',
    "$read = [120, 150, 85]",
    '$book = "Project Hail Mary"',
    'titles = ["Project Hail Mary", "The Midnight Library", "Educated"]',
    "pages = [384, 288, 312]",
    'books = Table([Col("Book", titles), Col("Pages", pages), Col("Pages read", $read), Col("Progress %", @Each([0, 1, 2], "i", $read[i] / pages[i]))])',
    'current = Stack([pick, left], "row")',
    'pick = Select("Current book", [SelectItem("Project Hail Mary", "Project Hail Mary"), SelectItem("The Midnight Library", "The Midnight Library"), SelectItem("Educated", "Educated")], $book)',
    'left = Metric("Pages left", @Sum(pages) - @Sum($read))',
    'actions = Stack([log, reset, ask], "row")',
    'log = Button("Log 50 pages", @Set($read, @Each([0, 1, 2], "i", titles[i] == $book ? $read[i] + 50 : $read[i])))',
    'reset = Button("Start over", @Reset($read), "secondary")',
    'ask = Button("When will I finish?", @ToAssistant("At 30 pages a day, when will I finish my books?"), "secondary")',
  ].join("\n"),
];

const dataExamples = [
  [
    'root = Sheet("Revenue by region", [filter, kpis, charts, table])',
    'data = Query("read_range", { address: "Sales!A1:D120" }, { rows: [] })',
    '$region = "All"',
    'filter = Select("Region", [SelectItem("All", "All"), SelectItem("North", "North"), SelectItem("South", "South")], $region)',
    'shown = $region == "All" ? data.rows : @Filter(data.rows, "region", "==", $region)',
    'kpis = Stack([total, orders, average], "row")',
    'total = Metric("Revenue", @Sum(shown.revenue))',
    'orders = Metric("Orders", @Count(shown))',
    'average = Metric("Average order", @Avg(shown.revenue))',
    "products = @Distinct(data.rows.product)",
    'byProduct = @Each(products, "p", @Sum(@Filter(shown, "product", "==", p).revenue))',
    'charts = Stack([bars, share], "row")',
    'bars = Chart("bar", "Revenue by product", products, [{ name: "Revenue", values: byProduct }])',
    'share = Chart("donut", "Share by product", products, [{ name: "Revenue", values: byProduct }])',
    'table = Table([Col("Product", products), Col("Revenue", byProduct)])',
  ].join("\n"),
];

const readRange = tool(
  "read_range",
  "Read the selected range: a header row and the rows under it. rows are objects keyed by the header text exactly. Use @Sum, @Filter, @Distinct and @Each on rows. Do not copy the values into the program.",
  { address: { type: "string" } },
  { address: { type: "string" }, headers: { type: "array" }, rows: { type: "array" } },
);

/** No selection: self-contained programs with literal data. No tools are offered. */
export const freshPromptOptions: PromptOptions = {
  preamble,
  additionalRules: freshRules,
  examples: freshExamples,
  editMode: true,
  bindings: true,
  builtinFunctions: true,
  toolCalls: false,
};

/** A selected range: the one tool that exists is read_range. */
export const dataPromptOptions: PromptOptions = {
  preamble,
  additionalRules: dataRules,
  examples: freshExamples.slice(0, 1),
  toolExamples: dataExamples,
  tools: [readRange],
  editMode: true,
  bindings: true,
  builtinFunctions: true,
  toolCalls: true,
};

/** Cut a `## Heading` section, up to the next `## ` heading, out of a generated prompt. */
function cutSection(prompt: string, heading: string, replacement = ""): string {
  const start = prompt.indexOf(`## ${heading}`);
  if (start < 0) return prompt;
  const next = prompt.indexOf("\n## ", start + 3);
  const end = next < 0 ? prompt.length : next + 1;
  return `${prompt.slice(0, start)}${replacement}${prompt.slice(end)}`;
}

const inputsSection = `## Inputs and filters

- Declare a $variable with a default, then bind it as the last argument: \`$region = "All"\` and \`Select("Region", [SelectItem("All", "All"), SelectItem("West", "West")], $region)\`.
- \`Input(name, placeholder, $var)\` shows an editable cell. A person types into it and every expression that reads $var is drawn again.
- Expressions that read $variables become Excel formulas, so the saved workbook keeps calculating.
- $variables hold simple values (strings or numbers), not lists or objects.
- A filter is an expression over the rows: \`shown = $region == "All" ? data.rows : @Filter(data.rows, "region", "==", $region)\`.

`;

const dataSection = `## Data

- The only data is the range the user selected, read with Query("read_range", { address }, { rows: [] }).
- Use the column names and categories you were given. Derive every number with builtins on data.rows, so the sheet follows the data when it changes.
- Hardcoded lists are only for labels and options that are not in the data.

`;

/** The system prompt for a model turn. `data` is for a selected range, the rest have no tools. */
export function systemPrompt(kind: "fresh" | "data"): string {
  const options = kind === "data" ? dataPromptOptions : freshPromptOptions;
  let prompt = generateSystemPrompt({ library: excelLibrary.toSpec(), promptOptions: options });
  // lang-core's generic sections name components this library does not have (FormControl,
  // TextContent) and a tool workflow the add-in does not run. Say what is true here instead.
  prompt = cutSection(prompt, "Interactive Filters", inputsSection);
  prompt = cutSection(prompt, "Forms");
  prompt = cutSection(prompt, "Mutation");
  prompt = cutSection(prompt, "Data Workflow", kind === "data" ? dataSection : "");
  if (kind === "fresh" && !prompt.includes("## Inputs and filters")) {
    prompt = prompt.replace("## Hoisting & Streaming", `${inputsSection}## Hoisting & Streaming`);
  }
  prompt = prompt.replaceAll("TextContent(", "Text(").replaceAll("FormControl(", "Stack(");
  return prompt.endsWith("\n") ? prompt : `${prompt}\n`;
}
