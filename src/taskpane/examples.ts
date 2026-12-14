/** The example prompts in the pane. `data` ones build on the selection, so they have no recording. */
export interface Example {
  id: string;
  label: string;
  text: string;
  data?: boolean;
}

export const EXAMPLES: Example[] = [
  { id: "loan", label: "Loan calculator", text: "Loan calculator: inputs for loan amount, annual interest rate and years. Show the monthly payment, total interest and total paid, and a chart of the balance by year." },
  { id: "inventory", label: "Coffee shop inventory", text: "Inventory for a small coffee shop: 8 items with on-hand quantity, reorder level and unit cost. Flag items below their reorder level, show the stock value, and chart on hand vs reorder level." },
  { id: "reading", label: "Reading tracker", text: "A reading tracker for one book with buttons to add 10 pages, add 50 pages and start over, plus pages read, pages left and progress." },
  { id: "selection", label: "Dashboard of my selection", text: "Make a dashboard of my selection: totals, a breakdown by category with a chart, and a filter.", data: true },
];
