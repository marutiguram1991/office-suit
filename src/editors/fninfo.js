// Function library: category, argument list and a one-line description for every formula function.
// Used by the Formulas tab and by the formula keypad (autocomplete + argument hints).
const RAW = `
SUM|Math|number1, [number2], …|Adds all the numbers
AVERAGE|Statistical|number1, [number2], …|Average (mean) of the numbers
AVG|Statistical|number1, [number2], …|Same as AVERAGE
MIN|Statistical|number1, [number2], …|Smallest number
MAX|Statistical|number1, [number2], …|Largest number
COUNT|Statistical|value1, [value2], …|Counts cells that contain numbers
COUNTA|Statistical|value1, [value2], …|Counts cells that are not empty
COUNTBLANK|Statistical|range|Counts empty cells
COUNTIF|Statistical|range, criteria|Counts cells that meet one condition, e.g. ">50" or "Paid"
COUNTIFS|Statistical|range1, criteria1, [range2, criteria2], …|Counts rows that meet all conditions
SUMIF|Math|range, criteria, [sum_range]|Adds cells that meet a condition
SUMIFS|Math|sum_range, range1, criteria1, [range2, criteria2], …|Adds cells that meet all conditions
AVERAGEIF|Statistical|range, criteria, [average_range]|Average of cells that meet a condition
AVERAGEIFS|Statistical|average_range, range1, criteria1, …|Average of cells that meet all conditions
MAXIFS|Statistical|max_range, range1, criteria1, …|Largest value that meets all conditions
MINIFS|Statistical|min_range, range1, criteria1, …|Smallest value that meets all conditions
SUBTOTAL|Math|function_num, ref1, …|Subtotal: 1 avg, 2 count, 3 counta, 4 max, 5 min, 9 sum…
PRODUCT|Math|number1, [number2], …|Multiplies the numbers
SUMPRODUCT|Math|array1, [array2], …|Multiplies matching items and adds the results
SUMSQ|Math|number1, …|Sum of squares
ROUND|Math|number, num_digits|Rounds to a number of digits
ROUNDUP|Math|number, num_digits|Rounds away from zero
ROUNDDOWN|Math|number, num_digits|Rounds toward zero
MROUND|Math|number, multiple|Rounds to the nearest multiple
INT|Math|number|Rounds down to a whole number
TRUNC|Math|number|Cuts off the decimal part
CEILING|Math|number, [significance]|Rounds up to a multiple
CEILING.MATH|Math|number, [significance]|Rounds up to a multiple
FLOOR|Math|number, [significance]|Rounds down to a multiple
FLOOR.MATH|Math|number, [significance]|Rounds down to a multiple
ABS|Math|number|Absolute value (no minus sign)
MOD|Math|number, divisor|Remainder after division
QUOTIENT|Math|numerator, denominator|Whole-number part of a division
POWER|Math|number, power|Number raised to a power
SQRT|Math|number|Square root
EXP|Math|number|e raised to a power
LN|Math|number|Natural logarithm
LOG|Math|number, [base]|Logarithm (base 10 by default)
LOG10|Math|number|Base-10 logarithm
PI|Math||The number π
RAND|Math||Random number between 0 and 1
RANDBETWEEN|Math|bottom, top|Random whole number in a range
SIGN|Math|number|1, 0 or -1
EVEN|Math|number|Rounds up to an even number
ODD|Math|number|Rounds up to an odd number
FACT|Math|number|Factorial
COMBIN|Math|number, number_chosen|Number of combinations
GCD|Math|number1, …|Greatest common divisor
LCM|Math|number1, …|Least common multiple
SIN|Math|angle_radians|Sine
COS|Math|angle_radians|Cosine
TAN|Math|angle_radians|Tangent
RADIANS|Math|degrees|Degrees to radians
DEGREES|Math|radians|Radians to degrees
MEDIAN|Statistical|number1, …|Middle value
MODE|Statistical|number1, …|Most frequent value
MODE.SNGL|Statistical|number1, …|Most frequent value
STDEV|Statistical|number1, …|Standard deviation (sample)
STDEV.S|Statistical|number1, …|Standard deviation (sample)
STDEV.P|Statistical|number1, …|Standard deviation (whole population)
STDEVP|Statistical|number1, …|Standard deviation (whole population)
VAR|Statistical|number1, …|Variance (sample)
VAR.S|Statistical|number1, …|Variance (sample)
VAR.P|Statistical|number1, …|Variance (whole population)
VARP|Statistical|number1, …|Variance (whole population)
LARGE|Statistical|array, k|k-th largest value
SMALL|Statistical|array, k|k-th smallest value
RANK|Statistical|number, ref, [order]|Rank of a number in a list
RANK.EQ|Statistical|number, ref, [order]|Rank of a number in a list
PERCENTILE|Statistical|array, k|k-th percentile (k from 0 to 1)
PERCENTILE.INC|Statistical|array, k|k-th percentile (k from 0 to 1)
QUARTILE|Statistical|array, quart|Quartile (0–4)
QUARTILE.INC|Statistical|array, quart|Quartile (0–4)
IF|Logical|logical_test, value_if_true, [value_if_false]|One value if a test is TRUE, another if FALSE
IFS|Logical|test1, value1, [test2, value2], …|First value whose test is TRUE
IFERROR|Logical|value, value_if_error|Replaces an error with another value
IFNA|Logical|value, value_if_na|Replaces #N/A with another value
AND|Logical|logical1, [logical2], …|TRUE if all are TRUE
OR|Logical|logical1, [logical2], …|TRUE if any is TRUE
NOT|Logical|logical|Reverses TRUE/FALSE
XOR|Logical|logical1, …|TRUE if an odd number are TRUE
SWITCH|Logical|expression, value1, result1, …, [default]|Matches a value against a list
LET|Logical|name1, value1, …, calculation|Names values to reuse inside a formula
CHOOSE|Lookup|index, value1, value2, …|Picks a value by its position
ISBLANK|Information|value|TRUE if the cell is empty
ISERROR|Information|value|TRUE if the value is an error
ISNUMBER|Information|value|TRUE if the value is a number
ISTEXT|Information|value|TRUE if the value is text
ISNONTEXT|Information|value|TRUE if the value is not text
ISLOGICAL|Information|value|TRUE if the value is TRUE/FALSE
ISEVEN|Information|number|TRUE if even
ISODD|Information|number|TRUE if odd
N|Information|value|Value as a number
T|Information|value|Value if it is text
NA|Information||Returns #N/A
VLOOKUP|Lookup|lookup_value, table_array, col_index_num, [range_lookup]|Finds a value in the first column and returns from another column (FALSE = exact)
HLOOKUP|Lookup|lookup_value, table_array, row_index_num, [range_lookup]|Like VLOOKUP but searches the first row
XLOOKUP|Lookup|lookup_value, lookup_array, return_array, [if_not_found]|Finds a value and returns the matching item — easier than VLOOKUP
INDEX|Lookup|array, row_num, [column_num]|Value at a row/column position
MATCH|Lookup|lookup_value, lookup_array, [match_type]|Position of a value (0 = exact)
XMATCH|Lookup|lookup_value, lookup_array, [match_mode]|Position of a value (exact by default)
OFFSET|Lookup|reference, rows, cols, [height], [width]|A range shifted from a starting cell
INDIRECT|Lookup|ref_text|A reference given as text, e.g. "B"&A1
ROW|Lookup|[reference]|Row number
COLUMN|Lookup|[reference]|Column number
ROWS|Lookup|array|Number of rows
COLUMNS|Lookup|array|Number of columns
FILTER|Array|array, include, [if_empty]|Rows that meet a condition — spills into cells below
SORT|Array|array, [sort_index], [sort_order], [by_col]|Sorted copy of a range (-1 = descending)
SORTBY|Array|array, by_array1, [order1], …|Sorts a range by another range
UNIQUE|Array|array, [by_col], [exactly_once]|List without duplicates
SEQUENCE|Array|rows, [columns], [start], [step]|List of numbers 1, 2, 3…
RANDARRAY|Array|[rows], [columns], [min], [max], [whole_number]|Block of random numbers
TRANSPOSE|Array|array|Turns rows into columns
VSTACK|Array|array1, [array2], …|Stacks ranges one below the other
HSTACK|Array|array1, [array2], …|Places ranges side by side
TAKE|Array|array, rows, [columns]|First (or last, if negative) rows/columns
DROP|Array|array, rows, [columns]|Removes first (or last) rows/columns
CHOOSECOLS|Array|array, col_num1, …|Picks columns from a range
CHOOSEROWS|Array|array, row_num1, …|Picks rows from a range
TEXTSPLIT|Text|text, col_delimiter, [row_delimiter]|Splits text into cells
LEN|Text|text|Number of characters
LEFT|Text|text, [num_chars]|First characters
RIGHT|Text|text, [num_chars]|Last characters
MID|Text|text, start_num, num_chars|Characters from the middle
UPPER|Text|text|CAPITAL LETTERS
LOWER|Text|text|small letters
PROPER|Text|text|Capitalises Each Word
INWORDS|Text|number, [style: 0 rupees, 1 plain words, 2 million/billion]|Amount in words, e.g. Rupees One Lakh Twenty Thousand Only
TRIM|Text|text|Removes extra spaces
CLEAN|Text|text|Removes non-printable characters
CONCAT|Text|text1, [text2], …|Joins text (also ranges)
CONCATENATE|Text|text1, [text2], …|Joins text
TEXTJOIN|Text|delimiter, ignore_empty, text1, …|Joins text with a separator
SPARKLINE|Information|range, [type: line / column / winloss], [color]|Draws a small chart of the numbers inside the cell
FIND|Text|find_text, within_text, [start_num]|Position of text (case-sensitive)
SEARCH|Text|find_text, within_text, [start_num]|Position of text (not case-sensitive)
SUBSTITUTE|Text|text, old_text, new_text|Replaces text
REPLACE|Text|old_text, start_num, num_chars, new_text|Replaces characters at a position
REPT|Text|text, number_times|Repeats text
EXACT|Text|text1, text2|TRUE if exactly the same
TEXT|Text|value, format_text|Number as formatted text, e.g. "0.00" or "dd/mm/yyyy"
VALUE|Text|text|Text to number
TEXTBEFORE|Text|text, delimiter, [instance]|Text before a delimiter
TEXTAFTER|Text|text, delimiter, [instance]|Text after a delimiter
CHAR|Text|number|Character from a code
CODE|Text|text|Code of the first character
UNICHAR|Text|number|Unicode character
UNICODE|Text|text|Unicode number of the first character
TODAY|Date & Time||Today's date
NOW|Date & Time||Current date and time
DATE|Date & Time|year, month, day|Builds a date
DATEVALUE|Date & Time|date_text|Text to date
YEAR|Date & Time|date|Year of a date
MONTH|Date & Time|date|Month (1–12)
DAY|Date & Time|date|Day of the month
WEEKDAY|Date & Time|date|Day of the week (1 = Sunday)
WEEKNUM|Date & Time|date|Week number of the year
DAYS|Date & Time|end_date, start_date|Days between two dates
DATEDIF|Date & Time|start_date, end_date, unit|Age / difference: "Y" years, "M" months, "D" days, "YM", "MD"
EDATE|Date & Time|start_date, months|Same day some months later
EOMONTH|Date & Time|start_date, months|Last day of a month
NETWORKDAYS|Date & Time|start_date, end_date|Working days (Mon–Fri) between dates
WORKDAY|Date & Time|start_date, days|Date after some working days
HOUR|Date & Time|time|Hour (0–23)
MINUTE|Date & Time|time|Minute
SECOND|Date & Time|time|Second
TIME|Date & Time|hour, minute, second|Builds a time
PMT|Financial|rate, nper, pv, [fv], [type]|Loan EMI per period (rate per period, e.g. 10%/12)
PV|Financial|rate, nper, pmt, [fv], [type]|Present value
FV|Financial|rate, nper, pmt, [pv]|Future value
NPER|Financial|rate, pmt, pv, [fv]|Number of payments
RATE|Financial|nper, pmt, pv, [fv]|Interest rate per period
NPV|Financial|rate, value1, …|Net present value
IRR|Financial|values, [guess]|Internal rate of return
XNPV|Financial|rate, values, dates|Net present value for irregular dates
XIRR|Financial|values, dates, [guess]|Internal rate of return for irregular dates
MIRR|Financial|values, finance_rate, reinvest_rate|Modified internal rate of return
SLN|Financial|cost, salvage, life|Straight-line depreciation per period
DB|Financial|cost, salvage, life, period, [month]|Declining balance depreciation
IPMT|Financial|rate, per, nper, pv, [fv], [type]|Interest portion of a loan payment
PPMT|Financial|rate, per, nper, pv, [fv], [type]|Principal portion of a loan payment
EFFECT|Financial|nominal_rate, npery|Effective annual interest rate
NOMINAL|Financial|effect_rate, npery|Nominal annual interest rate
CORREL|Statistical|array1, array2|Correlation coefficient between two ranges
PEARSON|Statistical|array1, array2|Pearson product-moment correlation
SLOPE|Statistical|known_ys, known_xs|Slope of the linear regression line
INTERCEPT|Statistical|known_ys, known_xs|Intercept of the linear regression line
RSQ|Statistical|known_ys, known_xs|R-squared goodness of fit
FORECAST|Statistical|x, known_ys, known_xs|Predicts a value using linear regression
PERCENTRANK|Statistical|array, x, [sig]|Percentile rank of a value
GEOMEAN|Statistical|number1, …|Geometric mean
HARMEAN|Statistical|number1, …|Harmonic mean
AVEDEV|Statistical|number1, …|Average absolute deviation
NUMBERVALUE|Text|text, [dec_sep], [group_sep]|Locale-independent text to number
REGEXMATCH|Text|text, pattern|TRUE if text matches regex
REGEXEXTRACT|Text|text, pattern|Extracts first regex match
REGEXREPLACE|Text|text, pattern, replacement|Replaces regex matches
ARRAYTOTEXT|Text|array, [format]|Converts array to comma-separated text
VALUETOTEXT|Text|value, [format]|Converts value to text
T|Text|value|Returns text if value is text, else empty
N|Information|value|Converts value to number
TYPE|Information|value|Returns data type code (1 num, 2 text, 4 bool, 16 err, 64 array)
HYPERLINK|Lookup|url, [label]|Displays clickable label for a link
BASE|Math|number, radix, [min_length]|Converts number to base 2–36 text
DECIMAL|Math|text, radix|Converts base 2–36 text to decimal
TOCOL|Array|array, [ignore], [scan_by_column]|Turns a range into one column
TOROW|Array|array, [ignore], [scan_by_column]|Turns a range into one row
WRAPROWS|Array|vector, wrap_count, [pad_with]|Wraps a list into rows of N
WRAPCOLS|Array|vector, wrap_count, [pad_with]|Wraps a list into columns of N
FIXED|Text|number, [decimals], [no_commas]|Number as text with fixed decimals
DOLLAR|Text|number, [decimals]|Number as $ currency text
ROMAN|Math|number|Number as Roman numerals (XIV)
ARABIC|Math|text|Roman numerals to a number
DEC2BIN|Math|number, [places]|Decimal to binary
BIN2DEC|Math|binary|Binary to decimal
DEC2HEX|Math|number, [places]|Decimal to hexadecimal
HEX2DEC|Math|hex|Hexadecimal to decimal
DEC2OCT|Math|number, [places]|Decimal to octal
OCT2DEC|Math|octal|Octal to decimal
LOOKUP|Lookup|lookup_value, lookup_vector, [result_vector]|Finds a value in a sorted list
DDB|Financial|cost, salvage, life, period, [factor]|Double-declining depreciation
CUMIPMT|Financial|rate, nper, pv, start, end, type|Total interest paid between two periods
CUMPRINC|Financial|rate, nper, pv, start, end, type|Total principal paid between two periods
ISOWEEKNUM|Date & Time|date|ISO week number of the year
YEARFRAC|Date & Time|start_date, end_date|Fraction of year between two dates
TIMEVALUE|Date & Time|time_text|Converts time string to Excel serial fraction
DAYS360|Date & Time|start_date, end_date|Days between dates on a 360-day year
BITAND|Math|a, b|Bitwise AND of two integers
BITOR|Math|a, b|Bitwise OR of two integers
BITXOR|Math|a, b|Bitwise XOR of two integers
`;
export const FN = {};
for (const line of RAW.trim().split('\n')) { const [n, cat, args, desc] = line.split('|'); FN[n] = { cat, args, desc }; }
export const CATEGORIES = ['Math', 'Statistical', 'Logical', 'Lookup', 'Array', 'Text', 'Date & Time', 'Financial', 'Information'];
export const POPULAR = ['SUM', 'AVERAGE', 'IF', 'COUNTIF', 'SUMIF', 'VLOOKUP', 'XLOOKUP', 'ROUND', 'MAX', 'MIN', 'TODAY', 'IFERROR', 'FILTER', 'UNIQUE', 'TEXT', 'CONCAT'];
