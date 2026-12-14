/**
 * How each of the 82 OpenUI default components is drawn in Excel. `full` means what the component
 * shows and does works on the sheet (size props map onto the grid); `partial` says what is missing and why.
 * docs/DEFAULT-LIBRARY.md is written from this map (npm run docs) and test/coverage.test.ts checks
 * that the map covers exactly the vendored library and that the document is current.
 */
export interface Coverage {
  status: "full" | "partial";
  /** The Excel objects it becomes. */
  excel: string;
  /** For partial: what is not there, and why. */
  gap?: string;
}

const full = (excel: string): Coverage => ({ status: "full", excel });
const partial = (excel: string, gap: string): Coverage => ({ status: "partial", excel, gap });

export const COVERAGE: Record<string, Coverage> = {
  // Layout
  Stack: partial("Children down the page (column) or across the columns (row), with the gap as empty rows or columns", "`align`, `justify` and `wrap` are ignored: children take whole columns of the 12-column grid"),
  Tabs: full("A strip of tab cells; clicking one shows its content below (session state)"),
  TabItem: full("The content under its tab cell"),
  Accordion: full("A header row per item with ▸/▾; clicking opens or closes it; the first starts open"),
  AccordionItem: full("Its header row and, while open, its content"),
  Steps: full("Numbered rows: number, title, details"),
  StepsItem: full("One numbered step row"),
  Carousel: partial("The slides side by side, each its own column block", "No paging: Excel shows all slides at once and scrolls sideways"),
  Separator: partial("A bottom border on an empty row", "`orientation: vertical` is drawn as the same horizontal rule; a sheet has no vertical divider between stacked blocks"),
  Modal: partial("Drawn in place while `open` is true, with a ✕ cell that sets it false", "Not an overlay: a sheet has no layer above the cells, so the dialog takes rows in the page"),
  // Content
  Card: full("A filled, bordered block by variant (card, sunk, clear) holding its children"),
  CardHeader: full("Title and subtitle rows, bold and muted"),
  TextContent: partial("Text in merged, wrapped cells, sized by `size`", "Inline markdown is flattened to plain text: one cell has one font"),
  MarkDownRenderer: partial("Headings, lists, a code fence in Consolas, a table as an Excel Table, a link-only line as a hyperlink", "Inline bold, italic and links inside a sentence are flattened to plain text"),
  Callout: partial("A tinted band by variant; `visible` bound to false hides it", "No three-second auto-dismiss: a sheet cell does not time out"),
  TextCallout: full("A tinted band with title and description"),
  Image: full("Excel's IMAGE() in a merged block, with the alt text"),
  ImageBlock: full("IMAGE() in a larger block"),
  ImageGallery: full("IMAGE() cells in a grid, with titles"),
  CodeBlock: full("Code lines in Consolas on a shaded block, the language above"),
  InlineHeader: full("Heading and description rows"),
  // Tables
  Table: full("An Excel Table (ListObject) with typed columns and formats; action columns are clickable cells"),
  Col: full("A table column: header, typed values, number format"),
  EditableTable: full("An Excel Table whose cells the person edits; per-column validation (select lists, numbers, dates), link columns as hyperlinks; edits go back to the bound value"),
  // Charts (2D)
  BarChart: full("A native column chart, clustered or stacked"),
  LineChart: partial("A native line chart; `natural` is a smoothed line", "`step` draws a straight line: Excel has no stepped line type"),
  AreaChart: partial("A native area chart, standard or stacked", "`natural` and `step` curves are drawn straight: Excel area charts have no smoothing"),
  RadarChart: full("A native radar chart"),
  HorizontalBarChart: full("A native bar chart, clustered or stacked"),
  Series: full("A chart series; drawn alone, its numbers as one line"),
  // Charts (1D)
  PieChart: partial("A native pie or doughnut chart", "`semiCircular` is drawn as a full circle: Office.js has no first-slice angle plus hidden half"),
  RadialChart: partial("A native doughnut chart of the same shares", "Excel has no radial bar chart"),
  SingleStackedBarChart: full("A native stacked bar chart: one bar, a series per part"),
  Slice: full("A pie slice; drawn alone, its label and value"),
  // Charts (scatter)
  ScatterChart: full("A native XY scatter chart with markers"),
  ScatterSeries: full("A scatter series; drawn alone, its points as one line"),
  Point: partial("A point of a scatter series", "The `z` size is ignored: Excel's scatter has no point size (a bubble chart would)"),
  // Forms
  Form: full("Its fields and buttons; every control stores its value under the form's name, which buttons send"),
  FormControl: full("Label, control, hint"),
  Label: full("A muted label cell"),
  Input: partial("A bound input cell with data validation from `type` and `rules` (number range, text length, email/URL pattern)", "`password` shows dots once drawn, but what the person types is visible until the cell is redrawn: Excel has no masked cell"),
  TextArea: full("A tall wrapped input cell with a length rule"),
  Select: full("A cell with an in-cell dropdown (list validation) bound to the value"),
  SelectItem: full("An item of the dropdown list"),
  DatePicker: partial("A real Excel date (serial, yyyy-mm-dd) with date validation; a range is two cells", "No calendar pop-up: Excel's date picker is not in the Office.js API"),
  Slider: partial("The number in a cell, kept between min and max by validation, with a data bar for its position", "No drag handle: a cell is typed into"),
  CheckBoxGroup: full("Excel's in-cell checkbox per item (ExcelApi 1.18), else a TRUE/FALSE dropdown that turns green; bound to the field"),
  CheckBoxItem: full("One checkbox cell and its label"),
  RadioGroup: full("One row per option; clicking a row picks it (●/○)"),
  RadioItem: full("One option row"),
  SwitchGroup: full("In-cell checkboxes as switches, label beside each"),
  SwitchItem: full("One switch cell"),
  ChipItem: full("One chip cell"),
  Chips: full("One cell per chip; a click picks it or toggles it (multiple)"),
  OptionCard: full("A two-row option card"),
  OptionCards: full("Cards two or three across; a click picks or toggles one"),
  // Buttons
  Button: full("A clickable cell by variant; a click runs its action (form, query, mutation, URL, message)"),
  Buttons: full("A row (or column) of button cells"),
  IconButton: partial("A clickable cell showing the icon as a Unicode glyph, the label as a note", "Icons are Unicode glyphs, not lucide drawings: a cell holds text"),
  // Data display
  TagBlock: full("A row of tag cells"),
  Tag: full("A small tinted cell by variant"),
  Icon: partial("The icon as a Unicode glyph in a cell", "A cell holds text, so lucide icons map to the nearest glyph; unknown names show a dot"),
  EntityList: full("Label and value rows with header and footer"),
  ListBlock: full("Numbered or thumbnail rows with title, subtitle and an action cell"),
  ListItem: full("One list row"),
  // Cards
  Text: full("A text cell by size and tone"),
  BoldText: full("Bold text; the `number` variant is a real number cell"),
  IconText: partial("Glyph and text in a row", "Icons are Unicode glyphs"),
  ImageText: full("IMAGE() beside a title and text"),
  ImageTextLarge: full("A large IMAGE() beside a title and text"),
  MetricIndicatorInline: full("Label, value and trend with ▲/▼ and tone"),
  MetricIndicatorWithStrikethrough: full("Value with the old value struck through, and the trend"),
  SnippetCardItem: full("A bordered card: title, snippet, source"),
  SnippetCardBlock: full("Snippet cards in a grid"),
  OverviewCardItem: full("A bordered card: label, value, change"),
  OverviewCardBlock: full("Overview cards in a grid"),
  ContextCardItem: partial("A card: image, title, body", "A background image is drawn above the text, not behind it: cells have no background pictures"),
  ContextCardBlock: full("Context cards in a grid"),
  CompositeCardItem: full("A card of its parts: tags, text, metrics, actions"),
  CompositeCardBlock: full("Composite cards in a grid"),
  VisualCardItem: partial("A card: image, title, text", "A background image is drawn above the text, not behind it"),
  VisualCardBlock: full("Visual cards in a grid"),
};

/** The markdown table for docs/DEFAULT-LIBRARY.md. */
export function coverageMarkdown(groups: { name: string; components: string[] }[], version: string): string {
  const all = Object.values(COVERAGE);
  const fullCount = all.filter((item) => item.status === "full").length;
  const lines = [
    "# The OpenUI default library in Excel",
    "",
    `All ${all.length} components of \`openuiLibrary\` from @openuidev/react-ui ${version}, drawn as native Excel objects by \`src/render/openui-paint.ts\`.`,
    `**${fullCount} full, ${all.length - fullCount} partial.** Full means what the component shows and does works on the sheet; size props (\`size\`, \`height\`, \`shape\`) map onto the 12-column grid and its row heights. Partial says what is missing and why.`,
    "",
    "Generated from `src/library/coverage.ts` by `npm run docs`; `test/coverage.test.ts` fails when this file or the map is out of date.",
    "The schemas, prompt and prompt options are vendored in `src/library/vendor/react-ui.json`; `test/openui-library.test.ts` checks the names, props and prompt against upstream.",
    "",
  ];
  for (const group of groups) {
    lines.push(`## ${group.name}`, "", "| Component | | Excel | Missing, and why |", "|---|---|---|---|");
    for (const name of group.components) {
      const item = COVERAGE[name];
      lines.push(`| ${name} | ${item.status} | ${item.excel.replaceAll("|", "\\|")} | ${(item.gap ?? "").replaceAll("|", "\\|")} |`);
    }
    lines.push("");
  }
  return lines.join("\n");
}
