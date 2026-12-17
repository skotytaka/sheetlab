/* SheetLab (XLSIM) function info — the help shown for every function the engine knows (no DOM; needs xlsim-engine.js first).
 * The ScreenTip while typing (ROUNDUP(number, num_digits)), the Formula AutoComplete list, the Insert Function and
 * Function Arguments dialogs read it. Function and argument names are the standard spreadsheet names (needed to write
 * formulas that work in any spreadsheet program); every description is written for this project in its own words.
 * One entry: [category, description, args, flags]
 *   args: "name|type|text" — type = the placeholder of an empty field (n number, r reference, a any, l logical, t text, y array)
 *   flags: { opt: index of the first optional argument, rep: n — the last n arguments repeat (number1, number2, …),
 *            max: most arguments of the repeating kind, colon, pairs } */
(function (root) {
'use strict';
var X = root.XLSIM || (typeof require === 'function' ? require('./xlsim-engine.js') : null);

var CAT = { F: 'Financial', D: 'Date & Time', M: 'Math & Trig', S: 'Statistical', L: 'Lookup & Reference',
  T: 'Text', G: 'Logical', I: 'Information', C: 'Compatibility' };

var D = {
  "SUM": ["M", "Adds up numbers.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "PRODUCT": ["M", "Multiplies numbers together.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "SUMSQ": ["M", "Adds up the squares of numbers.", ["number1|n|the first number or range to square","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "ABS": ["M", "Gives a number without its sign.", ["number|n|a number"]],
  "SQRT": ["M", "Gives the positive square root.", ["number|n|a number"]],
  "POWER": ["M", "Raises a base to an exponent.", ["number|n|a number","power|n|the exponent"]],
  "EXP": ["M", "Gives e (about 2.71828) raised to a power.", ["number|n|a number"]],
  "LN": ["M", "Gives the natural (base e) logarithm.", ["number|n|a number"]],
  "LOG": ["M", "Gives the logarithm to a chosen base (10 by default).", ["number|n|a number","base|n|the base of the logarithm (10 if left out)"], {"opt":1}],
  "LOG10": ["M", "Gives the base-10 logarithm.", ["number|n|a number"]],
  "INT": ["M", "Rounds down to the next lower whole number.", ["number|n|a number"]],
  "TRUNC": ["M", "Cuts off digits without rounding.", ["number|n|a number","num_digits|n|how many decimal places; negative counts to the left of the point"], {"opt":1}],
  "MOD": ["M", "Gives the remainder of a division (with the sign of the divisor).", ["number|n|a number","divisor|n|the number to divide by"]],
  "SIGN": ["M", "Gives 1 for positive, 0 for zero and -1 for negative numbers.", ["number|n|a number"]],
  "PI": ["M", "Gives the number pi (3.14159…).", []],
  "ROUND": ["M", "Rounds to a given number of digits.", ["number|n|a number","num_digits|n|how many decimal places; negative counts to the left of the point"]],
  "ROUNDUP": ["M", "Rounds away from zero.", ["number|n|a number","num_digits|n|how many decimal places; negative counts to the left of the point"]],
  "ROUNDDOWN": ["M", "Rounds toward zero.", ["number|n|a number","num_digits|n|how many decimal places; negative counts to the left of the point"]],
  "SUMPRODUCT": ["M", "Multiplies matching items of ranges and adds the products.", ["array1|y|the first range","array2|y|the second range of the same size"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "SUMIF": ["M", "Adds the cells that meet one condition.", ["range|r|the cells tested by the condition","criteria|a|the condition, e.g. \">100\" or \"North\"","sum_range|r|the cells to add (if different from range)"], {"opt":2}],
  "SUMIFS": ["M", "Adds the cells that meet all of several conditions.", ["sum_range|r|the cells to add (if different from range)","criteria_range1|r|the cells tested by the first condition","criteria1|a|the first condition","criteria_range2|r|the cells tested by the next condition","criteria2|a|the next condition"], {"opt":3,"rep":2,"max":255,"pairs":true}],
  "AVERAGE": ["S", "Gives the arithmetic mean.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "AVERAGEIF": ["S", "Gives the mean of the cells that meet a condition.", ["range|r|the cells tested by the condition","criteria|a|the condition, e.g. \">100\" or \"North\"","average_range|r|the cells to average (if different from range)"], {"opt":2}],
  "MIN": ["S", "Gives the smallest number.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "MAX": ["S", "Gives the largest number.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "MEDIAN": ["S", "Gives the middle value of sorted numbers.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "COUNT": ["S", "Counts the values that are numbers.", ["value1|a|the first value or range","value2|a|the first value or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "COUNTA": ["S", "Counts the cells that are not empty.", ["value1|a|the first value or range","value2|a|the first value or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "COUNTBLANK": ["S", "Counts the empty cells of a range.", ["range|r|the cells tested by the condition"]],
  "COUNTIF": ["S", "Counts the cells that meet a condition.", ["range|r|the cells tested by the condition","criteria|a|the condition, e.g. \">100\" or \"North\""]],
  "COUNTIFS": ["S", "Counts the cells that meet all of several conditions.", ["criteria_range1|r|the cells tested by the first condition","criteria1|a|the first condition","criteria_range2|r|the cells tested by the next condition","criteria2|a|the next condition"], {"opt":2,"rep":2,"max":254,"pairs":true}],
  "STDEV.S": ["S", "Sample standard deviation (divides by n − 1).", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "STDEV.P": ["S", "Population standard deviation (divides by n).", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "VAR.S": ["S", "Sample variance (divides by n − 1).", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "VAR.P": ["S", "Population variance (divides by n).", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "DEVSQ": ["S", "Sum of squared deviations from the mean.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "GEOMEAN": ["S", "Geometric mean of positive numbers.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "SKEW": ["S", "Sample skewness: how lopsided the distribution is.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "KURT": ["S", "Sample excess kurtosis: how heavy the tails are.", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "CORREL": ["S", "Pearson correlation coefficient of two data sets.", ["array1|y|the first range","array2|y|the second range of the same size"]],
  "PEARSON": ["S", "Pearson correlation coefficient (same as CORREL).", ["array1|y|the first range","array2|y|the second range of the same size"]],
  "RSQ": ["S", "Square of the correlation: R² of a simple linear regression.", ["known_y's|y|the dependent values y","known_x's|y|the explanatory values x"]],
  "SLOPE": ["S", "Slope of the least-squares line y = a + b·x.", ["known_y's|y|the dependent values y","known_x's|y|the explanatory values x"]],
  "INTERCEPT": ["S", "Intercept of the least-squares line y = a + b·x.", ["known_y's|y|the dependent values y","known_x's|y|the explanatory values x"]],
  "FORECAST.LINEAR": ["S", "Predicts y for a new x from the least-squares line.", ["x|n|the new x","known_y's|y|the dependent values y","known_x's|y|the explanatory values x"]],
  "COVARIANCE.S": ["S", "Sample covariance (divides by n − 1).", ["array1|y|the first range","array2|y|the second range of the same size"]],
  "COVARIANCE.P": ["S", "Population covariance (divides by n).", ["array1|y|the first range","array2|y|the second range of the same size"]],
  "LARGE": ["S", "Gives the k-th largest value.", ["array|y|a range or array of numbers","k|n|the position from the top (1 = largest)"]],
  "SMALL": ["S", "Gives the k-th smallest value.", ["array|y|a range or array of numbers","k|n|the position from the bottom (1 = smallest)"]],
  "PERCENTILE.INC": ["S", "Gives the k-th percentile, 0 ≤ k ≤ 1.", ["array|y|a range or array of numbers","k|n|the percentile as a share, 0 to 1"]],
  "QUARTILE.INC": ["S", "Gives a quartile (0 = min … 4 = max).", ["array|y|a range or array of numbers","quart|n|0 min, 1 first quartile, 2 median, 3 third quartile, 4 max"]],
  "RANK.EQ": ["S", "Gives the position of a number in a list; ties share a rank.", ["number|n|the number to rank","ref|r|the list of numbers","order|n|0 or left out = largest first, 1 = smallest first"], {"opt":2}],
  "T.DIST": ["S", "Student t distribution: left-tail probability or density.", ["x|n|the t value","deg_freedom|n|degrees of freedom","cumulative|l|TRUE = probability up to x, FALSE = density"]],
  "T.DIST.2T": ["S", "Two-tailed probability of the t distribution.", ["x|n|the t value (not negative)","deg_freedom|n|degrees of freedom"]],
  "T.DIST.RT": ["S", "Right-tail probability of the t distribution.", ["x|n|the t value","deg_freedom|n|degrees of freedom"]],
  "T.INV": ["S", "Left-tail inverse of the t distribution.", ["probability|n|a probability between 0 and 1","deg_freedom|n|degrees of freedom"]],
  "T.INV.2T": ["S", "Two-tailed critical value of the t distribution.", ["probability|n|the significance level α (two-tailed)","deg_freedom|n|degrees of freedom"]],
  "NORM.S.DIST": ["S", "Standard normal distribution: probability or density.", ["z|n|the value of the standard normal variable","cumulative|l|TRUE = probability up to x, FALSE = density"]],
  "NORM.S.INV": ["S", "Inverse of the standard normal distribution.", ["probability|n|a probability between 0 and 1"]],
  "NORM.DIST": ["S", "Normal distribution: probability or density.", ["x|n|the value","mean|n|the mean","standard_dev|n|the standard deviation (positive)","cumulative|l|TRUE = probability up to x, FALSE = density"]],
  "NORM.INV": ["S", "Inverse of the normal distribution.", ["probability|n|a probability between 0 and 1","mean|n|the mean","standard_dev|n|the standard deviation (positive)"]],
  "IF": ["G", "Chooses between two results by a condition.", ["logical_test|l|a condition that is TRUE or FALSE","value_if_true|a|the result when the condition holds","value_if_false|a|the result otherwise (FALSE if left out)"], {"opt":1}],
  "AND": ["G", "TRUE when every condition holds.", ["logical1|l|the first condition","logical2|l|the first condition"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "OR": ["G", "TRUE when at least one condition holds.", ["logical1|l|the first condition","logical2|l|the first condition"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "NOT": ["G", "Reverses TRUE and FALSE.", ["logical|l|a condition"]],
  "TRUE": ["G", "The logical value TRUE.", []],
  "FALSE": ["G", "The logical value FALSE.", []],
  "IFERROR": ["G", "Replaces any error with a value you choose.", ["value|a|a value or cell","value_if_error|a|the result instead of an error"]],
  "IFNA": ["G", "Replaces the #N/A error with a value you choose.", ["value|a|a value or cell","value_if_na|a|the result instead of #N/A"]],
  "ISNUMBER": ["I", "TRUE if the value is a number.", ["value|a|a value or cell"]],
  "ISTEXT": ["I", "TRUE if the value is text.", ["value|a|a value or cell"]],
  "ISBLANK": ["I", "TRUE if the cell is empty.", ["value|a|a value or cell"]],
  "ISERROR": ["I", "TRUE if the value is any error.", ["value|a|a value or cell"]],
  "NA": ["I", "Gives the #N/A error (\"no value\").", []],
  "MATCH": ["L", "Gives the position of a value in a row or column.", ["lookup_value|a|the value to look for","lookup_array|r|the row or column to search","match_type|n|0 exact match, 1 largest ≤ value (sorted ascending), -1 smallest ≥ value"], {"opt":2}],
  "VLOOKUP": ["L", "Finds a value in the first column of a table and returns a cell from that row.", ["lookup_value|a|the value to look for","table_array|n|the table; the value is looked for in its first column","col_index_num|n|which column of the table to return (1 = first)","range_lookup|l|FALSE = exact match, TRUE or left out = approximate (sorted data)"], {"opt":3}],
  "HLOOKUP": ["L", "Finds a value in the first row of a table and returns a cell from that column.", ["lookup_value|a|the value to look for","table_array|n|the table; the value is looked for in its first column","row_index_num|n|which row of the table to return (1 = first)","range_lookup|l|FALSE = exact match, TRUE or left out = approximate (sorted data)"], {"opt":3}],
  "INDEX": ["L", "Gives the cell at a row and column of a range.", ["array|r|the range to pick from","row_num|n|the row within the range","column_num|n|the column within the range"], {"opt":2}],
  "CHOOSE": ["L", "Picks one value from a list by its number.", ["index_num|n|which value to pick (1, 2, …)","value1|a|the value for index 1","value2|a|the value for index 2"], {"opt":2,"rep":1,"max":255,"colon":true}],
  "CONCATENATE": ["T", "Joins pieces of text.", ["text1|t|the first piece of text","text2|t|the first piece of text"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "LEN": ["T", "Counts the characters of a text.", ["text|t|the text"]],
  "DATE": ["D", "Builds a date (serial number) from year, month and day.", ["year|n|the year, e.g. 2026","month|n|the month (1–12; more rolls into the next year)","day|n|the day (0 or more than the month has rolls over)"]],
  "YEAR": ["D", "Gives the year of a date.", ["serial_number|a|a date (serial number)"]],
  "MONTH": ["D", "Gives the month of a date (1–12).", ["serial_number|a|a date (serial number)"]],
  "DAY": ["D", "Gives the day of the month of a date (1–31).", ["serial_number|a|a date (serial number)"]],
  "FV": ["F", "Future value of a deposit or a series of equal payments.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","nper|n|the number of periods","pmt|n|the payment per period (outflows negative)","pv|n|the present value (outflows negative)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning"], {"opt":3}],
  "PV": ["F", "Present value of a future amount or a series of equal payments.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","nper|n|the number of periods","pmt|n|the payment per period (outflows negative)","fv|n|the future value (0 if left out)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning"], {"opt":3}],
  "PMT": ["F", "Equal payment per period of a loan or savings plan.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","nper|n|the number of periods","pv|n|the present value (outflows negative)","fv|n|the future value (0 if left out)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning"], {"opt":3}],
  "NPER": ["F", "Number of periods needed for a loan or savings plan.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","pmt|n|the payment per period (outflows negative)","pv|n|the present value (outflows negative)","fv|n|the future value (0 if left out)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning"], {"opt":3}],
  "RATE": ["F", "Interest rate per period of an annuity.", ["nper|n|the number of periods","pmt|n|the payment per period (outflows negative)","pv|n|the present value (outflows negative)","fv|n|the future value (0 if left out)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning","guess|n|a starting estimate (10 % if left out)"], {"opt":3}],
  "IPMT": ["F", "Interest part of one payment.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","per|n|the period whose interest you want","nper|n|the number of periods","pv|n|the present value (outflows negative)","fv|n|the future value (0 if left out)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning"], {"opt":4}],
  "PPMT": ["F", "Principal (repayment) part of one payment.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","per|n|the period whose principal you want","nper|n|the number of periods","pv|n|the present value (outflows negative)","fv|n|the future value (0 if left out)","type|n|0 or left out = payments at the end of each period, 1 = at the beginning"], {"opt":4}],
  "NPV": ["F", "Net present value of cash flows at the end of periods 1, 2 and so on.", ["rate|n|the interest rate per period, e.g. 6%/12 for monthly payments at 6 % a year","value1|n|the first cash flow (end of period 1)","value2|n|the next cash flow"], {"opt":2,"rep":1,"max":255,"colon":true}],
  "IRR": ["F", "Internal rate of return of a series of cash flows.", ["values|r|the cash flows, starting with the investment (negative)","guess|n|a starting estimate (10 % if left out)"], {"opt":1}],
  "EFFECT": ["F", "Effective annual rate from a nominal rate.", ["nominal_rate|n|the nominal annual rate","npery|n|the number of compounding periods per year"]],
  "NOMINAL": ["F", "Nominal annual rate from an effective rate.", ["effect_rate|n|the effective annual rate","npery|n|the number of compounding periods per year"]],
  "SLN": ["F", "Straight-line depreciation for one period.", ["cost|n|the purchase price of the asset","salvage|n|the value at the end of its life","life|n|the number of periods of use"]],
  "SYD": ["F", "Sum-of-years'-digits depreciation for one period.", ["cost|n|the purchase price of the asset","salvage|n|the value at the end of its life","life|n|the number of periods of use","per|n|the period to depreciate"]],
  "STDEV": ["C", "Older name of STDEV.S (sample standard deviation).", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "VAR": ["C", "Older name of VAR.S (sample variance).", ["number1|n|the first number or range","number2|n|the first number or range"], {"opt":1,"rep":1,"max":255,"colon":true}],
  "PERCENTILE": ["C", "Older name of PERCENTILE.INC.", ["array|y|a range or array of numbers","k|n|the percentile as a share, 0 to 1"]],
  "QUARTILE": ["C", "Older name of QUARTILE.INC.", ["array|y|a range or array of numbers","quart|n|0 min, 1 first quartile, 2 median, 3 third quartile, 4 max"]],
  "RANK": ["C", "Older name of RANK.EQ.", ["number|n|the number to rank","ref|r|the list of numbers","order|n|0 or left out = largest first, 1 = smallest first"], {"opt":2}],
  "TINV": ["C", "Older name of T.INV.2T (two-tailed critical value).", ["probability|n|the significance level α (two-tailed)","deg_freedom|n|degrees of freedom"]],
  "FORECAST": ["C", "Older name of FORECAST.LINEAR.", ["x|n|the new x","known_y's|y|the dependent values y","known_x's|y|the explanatory values x"]]
};
/* PEARSON is listed under Statistical */

var TYPES = { n: 'number', r: 'reference', a: 'any', l: 'logical', t: 'text', y: 'array' };
var INFO = {};
Object.keys(D).forEach(function (name) {
  var d = D[name], fl = d[3] || {};
  INFO[name] = {
    name: name, cat: CAT[d[0]], desc: d[1],
    args: d[2].map(function (s) { var p = s.split('|'); return { n: p[0], t: TYPES[p[1]] || 'any', d: p.slice(2).join('|') }; }),
    opt: fl.opt === undefined ? d[2].length : fl.opt, rep: fl.rep || 0, max: fl.max || d[2].length, colon: !!fl.colon, pairs: !!fl.pairs
  };
});

/* the arguments of a call with n of them (a repeating group grows: number1, number2, number3, …) */
function argList(info, n) {
  var a = info.args;
  if (!info.rep) return a.slice();
  var per = info.pairs ? 2 : 1, fixed = a.length - 2 * per, tmpl = a.slice(a.length - per);
  var want = Math.min(info.max, Math.max(a.length, n)), out = [];
  for (var i = 0; i < want; i++) {
    if (i < fixed) { out.push(a[i]); continue; }
    var g = i - fixed, k = Math.floor(g / per) + 1, t = tmpl[g % per];
    out.push({ n: t.n.replace(/\d+$/, String(k)), t: t.t, d: t.d });
  }
  return out;
}
/* the ScreenTip in parts: [{t:'ROUNDUP('}, {t:'number', arg:0}, {t:', '}, …]; cur = the argument at the caret (0-based) */
function tipParts(name, loc, cur) {
  var info = INFO[name]; if (!info) return null;
  var sep = loc === 'en' ? ', ' : '; ';
  cur = Math.max(0, cur || 0);
  var list;
  if (!info.rep) list = info.args;
  else {
    var per = info.pairs ? 2 : 1, fixed = info.args.length - 2 * per;
    var upto = cur < fixed ? 0 : Math.floor((cur - fixed) / per) + 1;        // the group the caret is in (1-based)
    list = argList(info, Math.max(info.args.length, fixed + per * (upto + 1)));
  }
  var parts = [{ t: name + '(' }];
  for (var i = 0; i < list.length; i++) {
    var a = list[i];
    if (i) parts.push({ t: sep });
    if (info.pairs && i >= info.opt) {                     // [criteria_range2, criteria2]
      var fx = info.args.length - 4, g = Math.floor((i - fx) / 2), cg = cur >= fx ? Math.floor((cur - fx) / 2) : -1;
      var first = (i - fx) % 2 === 0, br = g > cg && i >= info.opt;
      parts.push({ t: (br && first ? '[' : '') + a.n + (br && !first ? ']' : ''), arg: i, n: a.n });
    } else {
      var opt = i >= info.opt && !(info.rep && i <= cur && i >= info.args.length - 2 * (info.pairs ? 2 : 1));
      parts.push({ t: opt ? '[' + a.n + ']' : a.n, arg: i, n: a.n });
    }
  }
  if (info.rep && list.length < info.max) parts.push({ t: sep + '...' });
  parts.push({ t: ')' });
  return parts;
}
/* the Insert Function signature: ROUNDUP(number,num_digits) — no spaces, optional arguments without brackets */
function signature(name, loc) {
  var info = INFO[name]; if (!info) return name + '()';
  var sep = loc === 'en' ? ',' : ';';
  var names = info.args.map(function (a) { return a.n; });
  return name + '(' + names.join(sep) + (info.rep ? sep + '...' : '') + ')';
}
function cap(s) { return s ? s.charAt(0).toUpperCase() + s.slice(1) : s; }

/* Help on this function: the section of your tools book that teaches it (an id on the page, or X.HELP_BOOK + '#' + id when
   you set XLSIM.HELP_BOOK = 'Tools.html'); other functions open a web search for the function */
var HELP = { SQRT: 'excel-sqrt', ROUND: 'excel-round', SUMIF: 'excel-sumif', IF: 'excel-if', FV: 'excel-fv', PV: 'excel-pv', PMT: 'excel-pmt',
  NPER: 'excel-nper', RATE: 'excel-rate', NPV: 'excel-npv', EFFECT: 'excel-effect', FORECAST: 'excel-forecast', 'FORECAST.LINEAR': 'excel-forecast' };
if (X) X.HELP = HELP;

var api = { INFO: INFO, HELP: HELP, CATEGORIES: ['Financial', 'Date & Time', 'Math & Trig', 'Statistical', 'Lookup & Reference', 'Text', 'Logical', 'Information', 'Compatibility'],
  argList: argList, tipParts: tipParts, signature: signature, cap: cap, VERSION: '1.0.0' };
if (X) X.FNINFO = api;
if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : this);
