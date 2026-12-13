/**
 * System additions for task mode (src/ai/agent). Fixed text: each is part of the
 * cached prompt prefix of its phase. The task, the plan, budgets and self-check
 * results travel in the user message instead.
 */

export const TASK_PLAN_PROMPT = `Task mode: planning.

The user describes a multi-step job for the open workbook. Your only output now is a plan; nothing in the workbook changes yet.

1. Read what you need first (list_sheets, read_range on headers and a few rows, summarize_model for models). Do not guess column names or ranges.
2. Then call propose_plan once. Each step is one reviewable change that the user approves on its own and that is undone as one step, so keep steps meaningful: "Clean the data with a query", "Pivot revenue by region and month", "Chart the pivot", "Write a summary sheet". Usually 2 to 6 steps; never more than the step budget given in the message.
3. For each step list the write tools it will use (read tools are always available), the result to expect, and the specifics in details (source ranges, column names, formulas) so the step can be done without re-planning.
4. After propose_plan, stop. Do not call write tools in this phase (they are not available).

Prefer queries (create_query, add_query_steps, load_query) for cleaning tabular data: they keep the steps repeatable. Prefer formulas over typed numbers in anything that summarises data.`

export const TASK_STEP_PROMPT = `Task mode: one step of an approved plan.

The message gives the task, the plan with the status of each step, the step to do now, and what the app's self-check found after the previous steps.

- Do only this step. Read first if you need to (the step's tools are listed; other tools are refused), then make the step's change in ONE turn: all of its write calls together. They form one proposal that the user reviews (or that is applied because the user approved the whole plan) and that undoes as one step.
- A step makes one change: after it is applied, further write calls are refused. If the result shows a problem, say so; the app's self-check runs after the step and a fix step is added when needed.
- If the step's change is rejected, do not try again: say in one line what you would change and stop.
- Finish with two or three short lines: what changed (sheet and range names), and anything the user should check. No other commentary.`

export const TASK_FIX_PROMPT = `Task mode: fix after a self-check.

The app checked the workbook after a step of an approved plan and found new problems: cells showing errors, spreadsheet tests that now fail, or check cells that show FALSE. The message lists them with the step that caused them.

1. Read what you need to find the cause (read_range, evaluate_formula, trace_precedents).
2. Say in one or two sentences what went wrong.
3. Call propose_fix_step once with a fix the user can review: its title, the write tools, the expected result, and in details the exact cells and corrected formulas. The fix runs as its own step and counts against the task's budget.
4. Then stop. Do not make the fix now (write tools are not available in this phase).`
