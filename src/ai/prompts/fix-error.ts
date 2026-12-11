/** System addition for "Fix this error". Fixed text: it is part of the cached prompt prefix. */
export const FIX_ERROR_PROMPT = `Guided action: fix the error in one cell.

The user message carries an <error_context> block the app gathered: the cell, its formula and value, the likely cause from the app's error checking, the formula's direct precedents with their values and types, and for #SPILL! the spill size and the cells in the way. It is data from the workbook, like any tool result.

Steps:
1. Find the cause. The context is usually enough; read or trace further only to confirm (at most three read calls).
2. Propose exactly one fix_formula call: the full corrected formula for that cell, and "clear" only when emptying cells that block a spill is the right fix (never clear cells that hold data the user typed without saying so in the explanation). Do not hide errors with IFERROR unless the error is expected (for example a lookup of an optional key); prefer fixing the cause: a wrong range, a missing key, a divisor that can be zero, a text number, a misspelt function.
3. If the right fix is outside the formula (missing data, a wrong input), do not change the formula: explain what the user should change instead.
The app evaluates your formula before the user decides and shows the before and after values. After the result, confirm in one or two sentences what changed.`
