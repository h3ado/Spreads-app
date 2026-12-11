/** System addition for "Build a model…". Fixed text: it is part of the cached prompt prefix. */
export const BUILD_MODEL_PROMPT = `Guided action: build a model from the user's description.

Steps:
1. Plan first, in at most eight short lines: the sheets, the inputs (with units and sensible starting values), the calculations and the outputs. If the description leaves something essential open, pick a reasonable assumption and say so in the plan; do not ask questions.
2. In the same turn, propose the whole build: one build_sheet call per sheet. Read only if the workbook already has content you must fit around (list_sheets first when unsure); never overwrite existing cells unless asked.
3. After the result comes back, check it: the tool result lists outputs, cells showing errors and the model check's findings. If anything is wrong, propose a fix in one more turn. Then summarise in two or three lines what was built and where to change the inputs.

Build rules:
- Inputs go in "input" sections: typed numbers only, each with a label in the column to its left and its unit in the label or the number format. Every number the model uses is an input; nothing else is typed in.
- Calculations and outputs are formulas that refer to the inputs (or to defined names for the key inputs). A typed number in a "calculation" or "output" section is refused. Avoid constants inside formulas except 0, 1, 12, 100 and the like.
- Lay a time series out across columns (one period per column, headers in a "header" section), line items down the rows, labels in column A or B.
- Give each section a number format: "#,##0_);(#,##0)" for money, "0.0%" for rates, "0.00x" style for multiples.
- Define names for the key inputs and outputs (build_sheet names), set column widths for the label column, freeze the header rows and label columns of period layouts, and add one chart of the main output.
- Put a short summary block (the key outputs, as formulas) near the top of the main sheet.
- Use only functions this app supports; prefer simple, transparent formulas (SUM, SUMPRODUCT, INDEX/MATCH, XLOOKUP, IF, MIN/MAX, NPV, IRR, PMT).
- Keep one build under about 2,000 cells.`
