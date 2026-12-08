import { c, type ParityCase } from './types'

/** Error values, how they propagate, and the logical and information functions that handle them. */
export const errors: ParityCase[] = [
  // --- The error values themselves ---
  c('=1/0', '#DIV/0!'),
  c('=NA()', '#N/A'),
  c('="a"+1', '#VALUE!'),
  c('=SQRT(-4)', '#NUM!'),
  c('=NOSUCHFUNCTION(1)', '#NAME?'),
  c('=undefinedname+1', '#NAME?'),
  c('=#REF!+1', '#REF!'),
  c('=SUM(C2:C4 D5:D6)', '#NULL!'), // ranges that do not intersect

  // --- Propagation ---
  c('=1+1/0', '#DIV/0!'),
  c('=SUM(1,1/0)', '#DIV/0!'),
  c('=R4', '#DIV/0!'),
  c('=R4+NA()', '#DIV/0!'), // the left operand's error wins
  c('=NA()+R4', '#N/A'),
  c('=AVERAGE(R2:R6)', '#DIV/0!'),
  c('=MAX(R2:R6)', '#DIV/0!'),
  c('=COUNT(R2:R6)', 4), // COUNT skips errors instead of returning them
  c('=IF(TRUE,1,1/0)', 1), // the branch not taken is not evaluated
  c('=IF(FALSE,1/0,2)', 2),
  c('=AND(TRUE,1/0)', '#DIV/0!'),
  c('=CHOOSE(1,"ok",1/0)', 'ok'),
  c('=LEN(1/0)', '#DIV/0!'),
  c('={1,2}/{1,0}', [[1, '#DIV/0!']]),

  // --- IFERROR / IFNA ---
  c('=IFERROR(1/0,"x")', 'x'),
  c('=IFERROR(10/2,"x")', 5),
  c('=IFERROR(NA(),0)', 0),
  c('=IFERROR(VLOOKUP("Zed",A2:D8,2,FALSE),"missing")', 'missing'),
  c('=IFERROR({1,2}/{1,0},-1)', [[1, -1]]),
  c('=IFERROR(1/0,1/0)', '#DIV/0!'),
  c('=IFNA(NA(),"none")', 'none'),
  c('=IFNA(1/0,"none")', '#DIV/0!'), // IFNA catches #N/A only
  c('=IFNA(VLOOKUP("Zed",A2:D8,2,FALSE),"missing")', 'missing'),
  c('=IFNA(5,"none")', 5),

  // --- Tests ---
  c('=ISERROR(1/0)', true),
  c('=ISERROR(NA())', true),
  c('=ISERROR(1)', false),
  c('=ISERR(NA())', false), // every error except #N/A
  c('=ISERR(1/0)', true),
  c('=ISNA(NA())', true),
  c('=ISNA(1/0)', false),
  c('=ISNUMBER(1)', true),
  c('=ISNUMBER("1")', false),
  c('=ISTEXT("a")', true),
  c('=ISNONTEXT(1)', true),
  c('=ISLOGICAL(TRUE)', true),
  c('=ISBLANK(F1)', true),
  c('=ISBLANK(A1)', false),
  c('=ISEVEN(4)', true),
  c('=ISODD(4)', false),
  c('=ISFORMULA(R4)', true),
  c('=ISFORMULA(R2)', false),
  c('=ERROR.TYPE(#NULL!)', 1),
  c('=ERROR.TYPE(1/0)', 2),
  c('=ERROR.TYPE("a"+1)', 3),
  c('=ERROR.TYPE(#REF!)', 4),
  c('=ERROR.TYPE(#NAME?)', 5),
  c('=ERROR.TYPE(SQRT(-1))', 6),
  c('=ERROR.TYPE(NA())', 7),
  c('=ERROR.TYPE(1)', '#N/A'),
  c('=TYPE(1)', 1),
  c('=TYPE("a")', 2),
  c('=TYPE(TRUE)', 4),
  c('=TYPE(1/0)', 16),
  c('=TYPE({1,2})', 64),
  c('=N(TRUE)', 1),
  c('=N("7")', 0),
  c('=N(5)', 5),

  // --- Logic ---
  c('=IF(1>0,"yes","no")', 'yes'),
  c('=IF(0,"yes")', false), // no value_if_false: FALSE
  c('=IF("",1,2)', '#VALUE!'),
  c('=IFS(1>2,"a",2>1,"b")', 'b'),
  c('=IFS(1>2,"a",3>4,"b")', '#N/A'), // no condition met
  c('=IFS(1>2,"a",TRUE,"else")', 'else'),
  c('=SWITCH(2,1,"a",2,"b")', 'b'),
  c('=SWITCH(9,1,"a",2,"b","other")', 'other'),
  c('=SWITCH(9,1,"a",2,"b")', '#N/A'),
  c('=SWITCH("B","a",1,"b",2)', 2),
  c('=AND(TRUE,1,"TRUE")', true),
  c('=AND(TRUE,0)', false),
  c('=OR(FALSE,0,1)', true),
  c('=XOR(TRUE,TRUE,TRUE)', true),
  c('=XOR(TRUE,TRUE)', false),
  c('=NOT(0)', true),
  c('=TRUE+TRUE', 2),
  c('=TRUE&1', 'TRUE1'),
  c('=1="1"', false), // a number never equals text
  c('="a"<"B"', true),
  c('="10"<"9"', true), // text compares as text
  c('=1<"a"', true), // numbers sort before text
  c('=FALSE<TRUE', true),
  c('="z"<FALSE', true), // text sorts before logicals
]
