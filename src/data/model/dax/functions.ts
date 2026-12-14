/**
 * The functions of the measure language, for autocomplete, highlighting and help.
 * The compiler (compile.ts) decides what each one means; this list only describes them.
 */

export type DaxFunctionGroup = 'aggregate' | 'iterator' | 'filter' | 'time' | 'logical' | 'math' | 'info' | 'date'

export interface DaxFunction {
  name: string
  signature: string
  description: string
  group: DaxFunctionGroup
}

const f = (name: string, signature: string, group: DaxFunctionGroup, description: string): DaxFunction => ({ name, signature, group, description })

export const DAX_FUNCTIONS: readonly DaxFunction[] = [
  f('SUM', 'SUM(Table[Column])', 'aggregate', 'Adds up a column over the rows in the filter context.'),
  f('AVERAGE', 'AVERAGE(Table[Column])', 'aggregate', 'Average of a column over the rows in the filter context.'),
  f('MIN', 'MIN(Table[Column]) or MIN(a, b)', 'aggregate', 'Smallest value of a column, or the smaller of two values.'),
  f('MAX', 'MAX(Table[Column]) or MAX(a, b)', 'aggregate', 'Largest value of a column, or the larger of two values.'),
  f('COUNT', 'COUNT(Table[Column])', 'aggregate', 'Number of non-blank values in a column.'),
  f('COUNTA', 'COUNTA(Table[Column])', 'aggregate', 'Number of non-blank values in a column.'),
  f('COUNTBLANK', 'COUNTBLANK(Table[Column])', 'aggregate', 'Number of blank values in a column.'),
  f('COUNTROWS', 'COUNTROWS(Table)', 'aggregate', 'Number of rows of a table in the filter context.'),
  f('DISTINCTCOUNT', 'DISTINCTCOUNT(Table[Column])', 'aggregate', 'Number of different values in a column.'),
  f('SUMX', 'SUMX(Table, expression)', 'iterator', 'Evaluates the expression for each row of the table and adds the results.'),
  f('AVERAGEX', 'AVERAGEX(Table, expression)', 'iterator', 'Average of the expression evaluated for each row.'),
  f('MINX', 'MINX(Table, expression)', 'iterator', 'Smallest result of the expression over the rows.'),
  f('MAXX', 'MAXX(Table, expression)', 'iterator', 'Largest result of the expression over the rows.'),
  f('COUNTX', 'COUNTX(Table, expression)', 'iterator', 'Number of rows where the expression is not blank.'),
  f('RELATED', 'RELATED(Table[Column])', 'iterator', 'In a row context: the value of a column of a related ("one" side) table.'),
  f('CALCULATE', 'CALCULATE(expression, filter, …)', 'filter', 'Evaluates the expression in a changed filter context: Table[Column] = value, ALL(…), FILTER(…), time intelligence.'),
  f('FILTER', 'FILTER(Table, condition)', 'filter', 'The rows of a table for which the condition is true.'),
  f('ALL', 'ALL(Table) or ALL(Table[Column], …)', 'filter', 'Removes the filters on a table or on columns.'),
  f('REMOVEFILTERS', 'REMOVEFILTERS(Table or Table[Column], …)', 'filter', 'Removes filters (same as ALL inside CALCULATE).'),
  f('ALLEXCEPT', 'ALLEXCEPT(Table, Table[Column], …)', 'filter', 'Removes the filters on a table except those on the listed columns.'),
  f('KEEPFILTERS', 'KEEPFILTERS(filter)', 'filter', 'Adds a filter without replacing the existing filter on its columns.'),
  f('VALUES', 'VALUES(Table[Column])', 'filter', 'The different values of a column in the filter context (to iterate over).'),
  f('TOTALYTD', 'TOTALYTD(expression, Dates[Date], [filter])', 'time', 'Year-to-date value of the expression.'),
  f('TOTALQTD', 'TOTALQTD(expression, Dates[Date], [filter])', 'time', 'Quarter-to-date value of the expression.'),
  f('TOTALMTD', 'TOTALMTD(expression, Dates[Date], [filter])', 'time', 'Month-to-date value of the expression.'),
  f('DATESYTD', 'DATESYTD(Dates[Date])', 'time', 'Dates from the start of the year to the last date in the filter context.'),
  f('DATESQTD', 'DATESQTD(Dates[Date])', 'time', 'Dates from the start of the quarter to the last date in the filter context.'),
  f('DATESMTD', 'DATESMTD(Dates[Date])', 'time', 'Dates from the start of the month to the last date in the filter context.'),
  f('SAMEPERIODLASTYEAR', 'SAMEPERIODLASTYEAR(Dates[Date])', 'time', 'The dates in the filter context, one year earlier.'),
  f('DATEADD', 'DATEADD(Dates[Date], number, DAY|MONTH|QUARTER|YEAR)', 'time', 'The dates in the filter context, shifted.'),
  f('DATESBETWEEN', 'DATESBETWEEN(Dates[Date], start, end)', 'time', 'Dates from start to end (a blank end means no limit).'),
  f('PREVIOUSDAY', 'PREVIOUSDAY(Dates[Date])', 'time', 'The day before the first date in the filter context.'),
  f('PREVIOUSMONTH', 'PREVIOUSMONTH(Dates[Date])', 'time', 'The whole month before the first date in the filter context.'),
  f('PREVIOUSQUARTER', 'PREVIOUSQUARTER(Dates[Date])', 'time', 'The whole quarter before the first date in the filter context.'),
  f('PREVIOUSYEAR', 'PREVIOUSYEAR(Dates[Date])', 'time', 'The whole year before the last date in the filter context.'),
  f('IF', 'IF(condition, then, [else])', 'logical', 'One value or another; a missing else is blank.'),
  f('SWITCH', 'SWITCH(expression, value, result, …, [else])', 'logical', 'The result for the first matching value. SWITCH(TRUE(), condition, result, …) tests conditions.'),
  f('AND', 'AND(a, b)', 'logical', 'True when both are true (also a && b).'),
  f('OR', 'OR(a, b)', 'logical', 'True when either is true (also a || b).'),
  f('NOT', 'NOT(a)', 'logical', 'The opposite of a.'),
  f('TRUE', 'TRUE()', 'logical', 'The value TRUE.'),
  f('FALSE', 'FALSE()', 'logical', 'The value FALSE.'),
  f('BLANK', 'BLANK()', 'info', 'A blank (empty) value.'),
  f('ISBLANK', 'ISBLANK(value)', 'info', 'True when the value is blank.'),
  f('COALESCE', 'COALESCE(a, b, …)', 'info', 'The first value that is not blank.'),
  f('DIVIDE', 'DIVIDE(numerator, denominator, [alternate])', 'math', 'Division that gives the alternate (blank by default) instead of an error when dividing by 0 or blank.'),
  f('ABS', 'ABS(number)', 'math', 'Absolute value.'),
  f('ROUND', 'ROUND(number, digits)', 'math', 'Rounds to a number of digits.'),
  f('INT', 'INT(number)', 'math', 'Rounds down to a whole number.'),
  f('SQRT', 'SQRT(number)', 'math', 'Square root.'),
  f('POWER', 'POWER(number, power)', 'math', 'A number raised to a power.'),
  f('YEAR', 'YEAR(date)', 'date', 'The year of a date.'),
  f('QUARTER', 'QUARTER(date)', 'date', 'The quarter of a date (1–4).'),
  f('MONTH', 'MONTH(date)', 'date', 'The month of a date (1–12).'),
  f('DAY', 'DAY(date)', 'date', 'The day of the month of a date.'),
  f('DATE', 'DATE(year, month, day)', 'date', 'A date.'),
]

export const DAX_FUNCTION_NAMES: ReadonlySet<string> = new Set(DAX_FUNCTIONS.map((fn) => fn.name))

/** Words that are arguments rather than functions (DATEADD's interval). */
export const DAX_KEYWORDS = ['DAY', 'MONTH', 'QUARTER', 'YEAR'] as const
