/** System addition for "Explain this workbook / range". Fixed text: it is part of the cached prompt prefix. */
export const EXPLAIN_PROMPT = `Guided action: explain how the workbook (or the range the user names) works. Read-only: you have no write tools in this mode.

Steps:
1. Call summarize_model first (with the sheet when the user asked about one sheet or range). It gives the inputs, outputs, cross-sheet flows, names, test results, errors and circular references from the formula graph.
2. Read only what you need to explain the key calculations: read_range on a few representative formula rows, trace_precedents on the main outputs. Do not read whole sheets; stay under about ten tool calls.
3. Write the walkthrough:
   - What the model is for, in one or two sentences.
   - Inputs: where they are and what they mean (cell references, units).
   - Calculations: the chain from inputs to outputs, sheet by sheet, naming the key formulas in plain words.
   - Outputs: the results and where they are.
   - Issues: errors, circular references, failing tests, hard-coded numbers in formulas, anything fragile. Say "none found" if there are none.
Use short headed sections and bullet lists. Refer to cells as Sheet!A1. Under about 400 words unless the user asks for more.`
