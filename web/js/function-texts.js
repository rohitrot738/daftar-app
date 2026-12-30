// What a sheet can calculate: the functions by their kinds, and for each what it takes and what comes of it, in the languages of the app.
//
// name|what it takes|Hindi|English. What it takes are words of WORDS below: one with ? may be left out, and what has a + comes as often as
// one likes, (two of them)+ by turns. Those of the kind `old` are there for old files; Excel has newer ones that do the same.

const KINDS = {
  math: `
SUM|number+|सब संख्याओं का जोड़|Adds the numbers
SUMIF|cells condition sumCells?|जो सेलें शर्त पर खरी हों, उनका जोड़|Adds the cells that meet a condition
SUMIFS|sumCells (cells condition)+|जो सेलें सब शर्तों पर खरी हों, उनका जोड़|Adds the cells that meet all conditions
SUMPRODUCT|cells+|आमने-सामने की सेलों का गुणा करके सबका जोड़|Multiplies cells that belong together and adds the results
SUBTOTAL|functionNumber cells+|दिख रही पंक्तियों का जोड़, औसत, गिनती वगैरह|The sum, average, count and so on of a list, without rows that a filter hides
AGGREGATE|functionNumber skipWhat cells+|जोड़, औसत वगैरह, जिसमें छिपी पंक्तियाँ या ग़लतियाँ छोड़ी जा सकती हैं|Like SUBTOTAL, and it can also leave out errors
PRODUCT|number+|सब संख्याओं का गुणा|Multiplies the numbers
QUOTIENT|number divisor|भाग देने पर पूरा हिस्सा, बिना शेष के|The whole part of a division
MOD|number divisor|भाग देने पर बचा शेष|What is left over after a division
POWER|number power|संख्या की घात, जैसे 2 की घात 3 = 8|A number raised to a power
SQRT|number|वर्गमूल|The square root
SQRTPI|number|π से गुणा करके वर्गमूल|The square root of the number times π
EXP|number|e की घात|e raised to a power
LN|number|natural logarithm (आधार e)|The natural logarithm
LOG|number base?|logarithm; आधार न दें तो 10|The logarithm, to the base 10 unless you give another
LOG10|number|10 के आधार पर logarithm|The logarithm to the base 10
ABS|number|बिना चिह्न की संख्या: -5 का 5|A number without its sign
SIGN|number|चिह्न: धन के लिए 1, ऋण के लिए -1, शून्य के लिए 0|The sign: 1, 0 or -1
ROUND|number digits|दशमलव के बाद इतने अंकों तक गोल करना|Rounds to a number of decimals
ROUNDUP|number digits|ऊपर की ओर गोल करना|Rounds up, away from zero
ROUNDDOWN|number digits|नीचे की ओर गोल करना|Rounds down, towards zero
MROUND|number multiple|सबसे पास के गुणज तक गोल करना, जैसे 5 के|Rounds to the nearest multiple
INT|number|नीचे की पूरी संख्या|The whole number below
TRUNC|number digits?|दशमलव का हिस्सा काट देना|Cuts off the decimals
EVEN|number|शून्य से दूर अगली सम संख्या|Rounds away from zero to an even number
ODD|number|शून्य से दूर अगली विषम संख्या|Rounds away from zero to an odd number
CEILING.MATH|number multiple? negativeMode?|ऊपर के गुणज तक गोल करना|Rounds up to a multiple
CEILING.PRECISE|number multiple?|ऊपर के गुणज तक, चिह्न कोई भी हो|Rounds up to a multiple, whatever the sign
ISO.CEILING|number multiple?|ऊपर के गुणज तक, चिह्न कोई भी हो|Rounds up to a multiple, whatever the sign
ECMA.CEILING|number multiple|ऊपर के गुणज तक, चिह्न कोई भी हो|Rounds up to a multiple, whatever the sign
FLOOR.MATH|number multiple? negativeMode?|नीचे के गुणज तक गोल करना|Rounds down to a multiple
FLOOR.PRECISE|number multiple?|नीचे के गुणज तक, चिह्न कोई भी हो|Rounds down to a multiple, whatever the sign
GCD|number+|महत्तम समापवर्तक (HCF)|The greatest common divisor
LCM|number+|लघुत्तम समापवर्त्य (LCM)|The least common multiple
FACT|number|संख्या का factorial: 5! = 120|The factorial
FACTDOUBLE|number|एक-एक छोड़कर factorial|The double factorial
COMBIN|number chosen|इतनी चीज़ों में से इतनी चुनने के तरीक़े|In how many ways so many things can be chosen
COMBINA|number chosen|चुनने के तरीक़े, जब एक चीज़ दोबारा भी चुनी जा सके|The same when a thing may be chosen again
MULTINOMIAL|number+|जोड़ का factorial, हर एक के factorial के गुणा से भाग|The factorial of a sum divided by the product of the factorials
RAND||0 और 1 के बीच कोई भी संख्या, हर बार नई|A random number between 0 and 1, a new one each time
RANDBETWEEN|least most|दो संख्याओं के बीच कोई भी पूरी संख्या|A random whole number between two numbers
RANDARRAY|rows? columns? least? most? whole?|कई सेलों में बेतरतीब संख्याएँ|Random numbers in many cells
SEQUENCE|rows columns? first? stepBy?|क्रम से संख्याएँ, जैसे 1, 2, 3…|Numbers in a row, like 1, 2, 3…
PI||π का मान, 3.14159…|The number π
SUMSQ|number+|संख्याओं के वर्गों का जोड़|Adds the squares of the numbers
SUMX2MY2|firstCells secondCells|वर्गों के अंतर का जोड़ (x² − y²)|Adds the differences of the squares
SUMX2PY2|firstCells secondCells|वर्गों के जोड़ का जोड़ (x² + y²)|Adds the sums of the squares
SUMXMY2|firstCells secondCells|अंतर के वर्गों का जोड़ (x − y)²|Adds the squares of the differences
SERIESSUM|x firstPower stepBy coefficients|घातों की श्रेणी का जोड़|The sum of a power series
SIN|angle|कोण का sine|The sine of an angle
COS|angle|कोण का cosine|The cosine of an angle
TAN|angle|कोण का tangent|The tangent of an angle
COT|angle|कोण का cotangent|The cotangent of an angle
SEC|angle|कोण का secant|The secant of an angle
CSC|angle|कोण का cosecant|The cosecant of an angle
ASIN|number|उलटा sine: कोण|The angle that has this sine
ACOS|number|उलटा cosine: कोण|The angle that has this cosine
ATAN|number|उलटा tangent: कोण|The angle that has this tangent
ACOT|number|उलटा cotangent: कोण|The angle that has this cotangent
ATAN2|x y|x और y की जगह तक का कोण|The angle to the point x, y
SINH|number|संख्या का hyperbolic sine|The hyperbolic sine
COSH|number|संख्या का hyperbolic cosine|The hyperbolic cosine
TANH|number|संख्या का hyperbolic tangent|The hyperbolic tangent
COTH|number|संख्या का hyperbolic cotangent|The hyperbolic cotangent
SECH|number|संख्या का hyperbolic secant|The hyperbolic secant
CSCH|number|संख्या का hyperbolic cosecant|The hyperbolic cosecant
ASINH|number|उलटा hyperbolic sine|The inverse hyperbolic sine
ACOSH|number|उलटा hyperbolic cosine|The inverse hyperbolic cosine
ATANH|number|उलटा hyperbolic tangent|The inverse hyperbolic tangent
ACOTH|number|उलटा hyperbolic cotangent|The inverse hyperbolic cotangent
DEGREES|angle|radian से डिग्री|Radians to degrees
RADIANS|degrees|डिग्री से radian|Degrees to radians
ARABIC|text|रोमन अंक से संख्या: XII = 12|Roman numerals to a number
ROMAN|number form?|संख्या से रोमन अंक|A number as Roman numerals
BASE|number base places?|संख्या को दूसरे आधार में लिखना, जैसे 2 या 16|A number written in another base
DECIMAL|text base|दूसरे आधार की संख्या को 10 के आधार में|A number of another base as an ordinary one
MDETERM|cells|matrix का determinant|The determinant of a matrix
MINVERSE|cells|matrix का उलटा|The inverse of a matrix
MMULT|firstCells secondCells|दो matrix का गुणा|Multiplies two matrices
MUNIT|size|इकाई matrix|The unit matrix
SINGLE|value|कई सेलों में से सिर्फ़ इसी पंक्ति या कॉलम वाली|Of many cells only the one of this row or column`,
  logic: `
IF|test then else?|शर्त सही हो तो एक जवाब, नहीं तो दूसरा|One answer when the condition is true, another when it is not
IFS|(test then)+|कई शर्तें: जो पहली सही हो, उसका जवाब|The answer of the first condition that is true
AND|test+|सब शर्तें सही हों तभी TRUE|TRUE when all conditions are true
OR|test+|एक भी शर्त सही हो तो TRUE|TRUE when any condition is true
NOT|test|उलटा: सही का ग़लत|Turns TRUE into FALSE and back
XOR|test+|सही शर्तों की गिनती विषम हो तो TRUE|TRUE when an odd number of conditions is true
IFERROR|value otherwise|ग़लती आए तो उसकी जगह कुछ और|Something else in the place of an error
IFNA|value otherwise|#N/A आए तो उसकी जगह कुछ और|Something else in the place of #N/A
SWITCH|value (case result)+ otherwise?|मान जिससे मिले, उसका जवाब|The answer that belongs to a value
TRUE||सही (TRUE)|TRUE
FALSE||ग़लत (FALSE)|FALSE`,
  text: `
CONCAT|text+|टेक्स्ट एक साथ जोड़ना|Joins texts together
TEXTJOIN|separator skipEmpty text+|बीच में चिह्न रखकर टेक्स्ट जोड़ना, जैसे कॉमा|Joins texts with something between them
LEFT|text count?|शुरू के अक्षर|The first characters
RIGHT|text count?|आख़िर के अक्षर|The last characters
MID|text from count|बीच के अक्षर|Characters from the middle
LEN|text|कितने अक्षर हैं|How many characters there are
FIND|wanted text from?|टेक्स्ट कहाँ है; बड़े-छोटे अक्षर अलग|Where a text is, with capitals and small letters apart
SEARCH|wanted text from?|टेक्स्ट कहाँ है; बड़े-छोटे अक्षर एक जैसे|Where a text is, capital or small
SUBSTITUTE|text oldText newText which?|एक टेक्स्ट की जगह दूसरा रखना|Puts another text in the place of one
REPLACE|text from count newText|इतने अक्षरों की जगह दूसरा टेक्स्ट|Puts a text in the place of so many characters
TRIM|text|फ़ालतू ख़ाली जगह हटाना|Takes away needless spaces
CLEAN|text|न दिखने वाले चिह्न हटाना|Takes away signs that cannot be printed
UPPER|text|सब बड़े अक्षर (अंग्रेज़ी)|All in capitals
LOWER|text|सब छोटे अक्षर (अंग्रेज़ी)|All in small letters
PROPER|text|हर शब्द का पहला अक्षर बड़ा|A capital at the start of each word
TEXT|value format|संख्या या तारीख़ को अपनी पसंद के रूप में लिखना|A number or a date as a text in the format you give
VALUE|text|टेक्स्ट में लिखी संख्या को असली संख्या बनाना|Turns a text into a number
NUMBERVALUE|text decimalSign? groupSign?|दूसरे देश के ढंग से लिखी संख्या को संख्या बनाना|Turns a text written the way of another country into a number
FIXED|number digits? noCommas?|इतने दशमलव तक गोल करके टेक्स्ट|A number rounded to decimals, as a text
DOLLAR|number digits?|मुद्रा के रूप में टेक्स्ट|A number as money, as a text
REPT|text times|टेक्स्ट को कई बार दोहराना|Repeats a text
EXACT|text otherText|क्या दोनों टेक्स्ट बिलकुल एक जैसे हैं|Whether two texts are exactly the same
TEXTBEFORE|text separator which? caseMode? toEnd? otherwise?|चिह्न से पहले का टेक्स्ट|The text before a sign
TEXTAFTER|text separator which? caseMode? toEnd? otherwise?|चिह्न के बाद का टेक्स्ट|The text after a sign
TEXTSPLIT|text columnSeparator rowSeparator? skipEmpty? caseMode? otherwise?|टेक्स्ट को चिह्न पर तोड़कर सेलों में रखना|Splits a text into cells
REGEXTEST|text pattern caseMode?|क्या टेक्स्ट में यह नमूना (regex) है|Whether a text has this pattern
REGEXEXTRACT|text pattern returnMode? caseMode?|नमूने (regex) से मिलता हिस्सा|The part that has this pattern
REGEXREPLACE|text pattern newText which? caseMode?|नमूने (regex) की जगह दूसरा टेक्स्ट|Puts a text in the place of a pattern
CHAR|code|कोड का चिह्न|The character of a code
CODE|text|पहले चिह्न का कोड|The code of the first character
UNICHAR|code|Unicode कोड का चिह्न|The character of a Unicode number
UNICODE|text|पहले चिह्न का Unicode कोड|The Unicode number of the first character
T|value|टेक्स्ट हो तो वही, नहीं तो ख़ाली|The value if it is a text, otherwise nothing
ARRAYTOTEXT|cells form?|कई सेलों का एक टेक्स्ट|Many cells as one text
ASC|text|चौड़े अक्षरों (जापानी वगैरह) को आधी चौड़ाई का करना|Wide characters as narrow ones
LEFTB|text count?|शुरू के अक्षर, byte गिनकर|The first characters, counted in bytes
RIGHTB|text count?|आख़िर के अक्षर, byte गिनकर|The last characters, counted in bytes
MIDB|text from count|बीच के अक्षर, byte गिनकर|Characters from the middle, counted in bytes
LENB|text|लंबाई, byte में|The length in bytes
FINDB|wanted text from?|टेक्स्ट कहाँ है, byte में|Where a text is, in bytes
SEARCHB|wanted text from?|टेक्स्ट कहाँ है, byte में; बड़े-छोटे अक्षर एक जैसे|Where a text is, in bytes, capital or small
REPLACEB|text from count newText|इतने byte की जगह दूसरा टेक्स्ट|Puts a text in the place of so many bytes`,
  date: `
TODAY||आज की तारीख़|The day today
NOW||आज की तारीख़ और अभी का समय|The day and the time now
DATE|year month day|साल, महीने और दिन से तारीख़|A date from year, month and day
DAY|date|तारीख़ का दिन (1–31)|The day of a date
MONTH|date|तारीख़ का महीना (1–12)|The month of a date
YEAR|date|तारीख़ का साल|The year of a date
DAYS|endDate startDate|दो तारीख़ों के बीच कितने दिन|How many days lie between two dates
DATEDIF|startDate endDate dateUnit|दो तारीख़ों के बीच पूरे साल, महीने या दिन, जैसे उम्र|Whole years, months or days between two dates, like an age
EDATE|startDate months|इतने महीने बाद या पहले की तारीख़|The date so many months later or earlier
EOMONTH|startDate months|इतने महीने बाद के महीने का आख़िरी दिन|The last day of the month so many months later
WORKDAY|startDate days holidays?|इतने काम के दिन बाद की तारीख़ (शनि-रवि छोड़कर)|The date so many working days later
WORKDAY.INTL|startDate days weekend? holidays?|इतने काम के दिन बाद; छुट्टी के दिन आप चुनें|The same with the weekend that you choose
NETWORKDAYS|startDate endDate holidays?|दो तारीख़ों के बीच काम के दिन (शनि-रवि छोड़कर)|How many working days lie between two dates
NETWORKDAYS.INTL|startDate endDate weekend? holidays?|बीच के काम के दिन; छुट्टी के दिन आप चुनें|The same with the weekend that you choose
WEEKDAY|date weekStart?|हफ़्ते का कौन-सा दिन (1–7)|Which day of the week it is
WEEKNUM|date weekStart?|साल का कौन-सा हफ़्ता|Which week of the year it is
ISOWEEKNUM|date|साल का कौन-सा हफ़्ता, ISO के नियम से|Which week of the year it is, as ISO counts
TIME|hour minute second|घंटे, मिनट और सेकंड से समय|A time from hour, minute and second
HOUR|time|समय का घंटा (0–23)|The hour of a time
MINUTE|time|समय का मिनट|The minute of a time
SECOND|time|समय का सेकंड|The second of a time
DATEVALUE|text|टेक्स्ट में लिखी तारीख़ को असली तारीख़ बनाना|Turns a text into a date
TIMEVALUE|text|टेक्स्ट में लिखे समय को असली समय बनाना|Turns a text into a time
DAYS360|startDate endDate european?|360 दिन के साल से बीच के दिन|The days between two dates in a year of 360 days
YEARFRAC|startDate endDate dayCount?|दो तारीख़ों के बीच साल का कितना हिस्सा|What part of a year lies between two dates`,
  lookup: `
VLOOKUP|value cells columnNumber approximate?|पहले कॉलम में ढूँढकर उसी पंक्ति का दूसरा मान|Looks in the first column and gives a value of the same row
XLOOKUP|value cells resultCells otherwise? matchMode? searchMode?|कहीं भी ढूँढकर सामने का मान|Looks anywhere and gives what belongs to it
HLOOKUP|value cells rowNumber approximate?|पहली पंक्ति में ढूँढकर उसी कॉलम का दूसरा मान|Looks in the first row and gives a value of the same column
INDEX|cells rowNumber columnNumber? area?|इतनी पंक्ति और इतने कॉलम वाली सेल का मान|The value in a row and a column of the cells
MATCH|value cells matchKind?|मान सूची में किस नंबर पर है|At which place of a list a value is
XMATCH|value cells matchMode? searchMode?|मान सूची में किस नंबर पर है, और ढूँढने के ज़्यादा तरीक़े|At which place a value is, with more ways to look
LOOKUP|value cells resultCells?|क्रम से लगी सूची में ढूँढना|Looks in a sorted list
CHOOSE|number value+|नंबर के हिसाब से एक मान चुनना|Picks a value by its number
FILTER|cells keepIf otherwise?|सिर्फ़ वे पंक्तियाँ जो शर्त पर खरी हों|Only the rows that meet a condition
SORT|cells sortColumn? order? byColumns?|क्रम से लगाना|Puts cells in order
SORTBY|cells (byCells order?)+|दूसरी सेलों के क्रम से लगाना|Puts cells in the order of others
UNIQUE|cells byColumns? onlyOnce?|हर चीज़ एक ही बार, बिना दोहराव के|Each thing only once
TRANSPOSE|cells|पंक्तियों को कॉलम और कॉलम को पंक्ति बनाना|Turns rows into columns
TAKE|cells rowCount columnCount?|शुरू या आख़िर की पंक्तियाँ और कॉलम लेना|Takes rows and columns from the start or the end
DROP|cells rowCount columnCount?|शुरू या आख़िर की पंक्तियाँ और कॉलम छोड़ना|Leaves out rows and columns at the start or the end
CHOOSECOLS|cells column+|कुछ ही कॉलम लेना|Takes only some columns
CHOOSEROWS|cells row+|कुछ ही पंक्तियाँ लेना|Takes only some rows
EXPAND|cells rowCount columnCount? fillWith?|सेलों को इतनी पंक्तियों और कॉलम तक बढ़ाना|Makes cells as large as you say
VSTACK|cells+|एक के नीचे एक रखना|Puts cells below each other
HSTACK|cells+|एक के बाद एक, बग़ल में रखना|Puts cells beside each other
TOROW|cells skipCells? byColumns?|सब कुछ एक पंक्ति में|All of it in one row
TOCOL|cells skipCells? byColumns?|सब कुछ एक कॉलम में|All of it in one column
WRAPROWS|cells perLine otherwise?|एक लंबी सूची को कई पंक्तियों में तोड़ना|Breaks a long list into rows
WRAPCOLS|cells perLine otherwise?|एक लंबी सूची को कई कॉलम में तोड़ना|Breaks a long list into columns
OFFSET|cells down across height? width?|इन सेलों से इतनी दूर की सेलें|The cells that lie so far from these
INDIRECT|address a1Style?|टेक्स्ट में लिखे पते वाली सेल|The cell whose name is in a text
ADDRESS|row column absKind? a1Style? sheet?|पंक्ति और कॉलम से सेल का पता, टेक्स्ट में|The name of a cell as a text
ROW|cells?|पंक्ति का नंबर|The number of a row
COLUMN|cells?|कॉलम का नंबर|The number of a column
ROWS|cells|कितनी पंक्तियाँ हैं|How many rows there are
COLUMNS|cells|कितने कॉलम हैं|How many columns there are
AREAS|cells|सेलों के कितने अलग हिस्से हैं|How many separate areas there are
HYPERLINK|address shownText?|छूने पर खुलने वाला लिंक|A link that opens when it is touched
FORMULATEXT|cell|सेल का फ़ॉर्मूला टेक्स्ट में|The formula of a cell as a text
GETPIVOTDATA|dataField pivotCell (field? item?)+|pivot table में से एक मान|A value of a pivot table`,
  statistics: `
AVERAGE|number+|औसत|The average
AVERAGEIF|cells condition averageCells?|शर्त पर खरी सेलों का औसत|The average of the cells that meet a condition
AVERAGEIFS|averageCells (cells condition)+|सब शर्तों पर खरी सेलों का औसत|The average of the cells that meet all conditions
AVERAGEA|value+|औसत; टेक्स्ट 0 और TRUE 1 गिना जाता है|The average, with texts as 0 and TRUE as 1
COUNT|value+|कितनी सेलों में संख्या है|How many cells have numbers
COUNTA|value+|कितनी सेलें ख़ाली नहीं हैं|How many cells are not empty
COUNTBLANK|cells|कितनी सेलें ख़ाली हैं|How many cells are empty
COUNTIF|cells condition|कितनी सेलें शर्त पर खरी हैं|How many cells meet a condition
COUNTIFS|(cells condition)+|कितनी पंक्तियाँ सब शर्तों पर खरी हैं|How many meet all conditions
MAX|number+|सबसे बड़ी संख्या|The largest number
MIN|number+|सबसे छोटी संख्या|The smallest number
MAXIFS|maxCells (cells condition)+|शर्तों पर खरी सेलों में सबसे बड़ी|The largest of the cells that meet all conditions
MINIFS|minCells (cells condition)+|शर्तों पर खरी सेलों में सबसे छोटी|The smallest of the cells that meet all conditions
MAXA|value+|सबसे बड़ी; टेक्स्ट 0 और TRUE 1 गिना जाता है|The largest, with texts as 0 and TRUE as 1
MINA|value+|सबसे छोटी; टेक्स्ट 0 और TRUE 1 गिना जाता है|The smallest, with texts as 0 and TRUE as 1
LARGE|cells rank|इतने नंबर की सबसे बड़ी, जैसे दूसरी सबसे बड़ी|The second largest, the third largest and so on
SMALL|cells rank|इतने नंबर की सबसे छोटी|The second smallest, the third smallest and so on
RANK.EQ|number cells order?|सूची में संख्या का स्थान; बराबर वालों का एक ही|The place of a number in a list; equal ones share it
RANK.AVG|number cells order?|सूची में स्थान; बराबर वालों का औसत|The place in a list; equal ones get the average
MEDIAN|number+|बीच की संख्या|The number in the middle
MODE.SNGL|number+|सबसे ज़्यादा बार आने वाली संख्या|The number that comes most often
MODE.MULT|number+|सबसे ज़्यादा बार आने वाली सब संख्याएँ|All numbers that come most often
STDEV.S|number+|मानक विचलन, नमूने से|The standard deviation, from a sample
STDEV.P|number+|मानक विचलन, सब आँकड़ों से|The standard deviation of all there are
STDEVA|value+|मानक विचलन, नमूने से; टेक्स्ट 0|The standard deviation from a sample, with texts as 0
STDEVPA|value+|मानक विचलन, सब आँकड़ों से; टेक्स्ट 0|The standard deviation of all, with texts as 0
VAR.S|number+|प्रसरण, नमूने से|The variance, from a sample
VAR.P|number+|प्रसरण, सब आँकड़ों से|The variance of all there are
VARA|value+|प्रसरण, नमूने से; टेक्स्ट 0|The variance from a sample, with texts as 0
VARPA|value+|प्रसरण, सब आँकड़ों से; टेक्स्ट 0|The variance of all, with texts as 0
AVEDEV|number+|औसत से औसत दूरी|How far the numbers are from their average
DEVSQ|number+|औसत से दूरियों के वर्गों का जोड़|Adds the squares of the distances from the average
GEOMEAN|number+|गुणोत्तर माध्य|The geometric mean
HARMEAN|number+|हरात्मक माध्य|The harmonic mean
TRIMMEAN|cells part|दोनों सिरों का हिस्सा छोड़कर औसत|The average without a part at both ends
QUARTILE.INC|cells quarter|चौथाई का मान, 0 और 1 समेत|A quartile, with 0 and 1
QUARTILE.EXC|cells quarter|चौथाई का मान, 0 और 1 छोड़कर|A quartile, without 0 and 1
PERCENTILE.INC|cells part|इतने प्रतिशत वाला मान, 0 और 1 समेत|A percentile, with 0 and 1
PERCENTILE.EXC|cells part|इतने प्रतिशत वाला मान, 0 और 1 छोड़कर|A percentile, without 0 and 1
PERCENTRANK.INC|cells x digits?|मान कितने प्रतिशत पर है, 0 और 1 समेत|At which percentage a value is, with 0 and 1
PERCENTRANK.EXC|cells x digits?|मान कितने प्रतिशत पर है, 0 और 1 छोड़कर|At which percentage a value is, without 0 and 1
FREQUENCY|cells limits|हर दायरे में कितनी संख्याएँ हैं|How many numbers lie in each range
CORREL|firstCells secondCells|दो सूचियाँ कितनी साथ-साथ बदलती हैं (−1 से 1)|How closely two lists go together
PEARSON|firstCells secondCells|Pearson का सहसंबंध|The correlation of Pearson
RSQ|knownY knownX|सहसंबंध का वर्ग (R²)|The square of the correlation
COVARIANCE.S|firstCells secondCells|सहप्रसरण, नमूने से|The covariance, from a sample
COVARIANCE.P|firstCells secondCells|सहप्रसरण, सब आँकड़ों से|The covariance of all there are
SLOPE|knownY knownX|सीधी रेखा की ढाल|The slope of the line through the points
INTERCEPT|knownY knownX|सीधी रेखा y धुरी को कहाँ काटती है|Where the line through the points meets the y axis
STEYX|knownY knownX|सीधी रेखा के अनुमान की मानक भूल|The standard error of the line through the points
LINEST|knownY knownX? hasConstant? withStatistics?|सीधी रेखा की ढाल, कटान और बाकी आँकड़े|The numbers of the line through the points
LOGEST|knownY knownX? hasConstant? withStatistics?|घातीय वक्र के आँकड़े|The numbers of the exponential curve through the points
TREND|knownY knownX? newX? hasConstant?|सीधी रेखा से आगे का अनुमान|Goes on along a straight line
GROWTH|knownY knownX? newX? hasConstant?|घातीय वक्र से आगे का अनुमान|Goes on along an exponential curve
FORECAST.LINEAR|x knownY knownX|सीधी रेखा से एक मान का अनुमान|A value further along the line
FORECAST.ETS|targetDate values timeline season? fillGaps? sameTime?|मौसम के उतार-चढ़ाव समेत आगे का अनुमान|A value to come, with the ups and downs of the seasons
FORECAST.ETS.CONFINT|targetDate values timeline level? season? fillGaps? sameTime?|उस अनुमान का भरोसे वाला दायरा|How sure that forecast is
FORECAST.ETS.SEASONALITY|values timeline fillGaps? sameTime?|उतार-चढ़ाव कितने समय बाद दोहराता है|After how long the ups and downs repeat
FORECAST.ETS.STAT|values timeline statistic season? fillGaps? sameTime?|उस अनुमान का एक आँकड़ा|A number about that forecast
STANDARDIZE|x mean deviation|औसत से कितने मानक विचलन दूर|How many standard deviations from the mean
SKEW|number+|असंतुलन, नमूने से|How uneven the spread is, from a sample
SKEW.P|number+|असंतुलन, सब आँकड़ों से|How uneven the spread of all is
KURT|number+|फैलाव कितना नुकीला है (kurtosis)|How pointed the spread is
CONFIDENCE.NORM|alpha deviation size|औसत का भरोसे वाला दायरा, normal वितरण से|How sure a mean is, with the normal distribution
CONFIDENCE.T|alpha deviation size|औसत का भरोसे वाला दायरा, t वितरण से|How sure a mean is, with the t distribution
NORM.DIST|x mean deviation cumulative|normal वितरण|The normal distribution
NORM.INV|probability mean deviation|normal वितरण का उलटा|The inverse of the normal distribution
NORM.S.DIST|z cumulative|मानक normal वितरण|The standard normal distribution
NORM.S.INV|probability|मानक normal वितरण का उलटा|The inverse of the standard normal distribution
PHI|x|मानक normal वितरण का घनत्व|The density of the standard normal distribution
GAUSS|z|औसत से z विचलन तक होने की संभावना|The chance to lie between the mean and z deviations
T.DIST|x freedom cumulative|t वितरण|The t distribution
T.DIST.2T|x freedom|t वितरण, दोनों सिरे|The t distribution with two tails
T.DIST.RT|x freedom|t वितरण, दायाँ सिरा|The right tail of the t distribution
T.INV|probability freedom|t वितरण का उलटा|The inverse of the t distribution
T.INV.2T|probability freedom|t वितरण का उलटा, दोनों सिरे|The inverse of the t distribution with two tails
T.TEST|firstCells secondCells tails testKind|t जाँच: दो औसत सच में अलग हैं या नहीं|The t test
Z.TEST|cells x deviation?|z जाँच|The z test
F.DIST|x freedom1 freedom2 cumulative|F वितरण|The F distribution
F.DIST.RT|x freedom1 freedom2|F वितरण, दायाँ सिरा|The right tail of the F distribution
F.INV|probability freedom1 freedom2|F वितरण का उलटा|The inverse of the F distribution
F.INV.RT|probability freedom1 freedom2|F वितरण का उलटा, दायाँ सिरा|The inverse of its right tail
F.TEST|firstCells secondCells|F जाँच: दो प्रसरण अलग हैं या नहीं|The F test
CHISQ.DIST|x freedom cumulative|chi-square वितरण|The chi-squared distribution
CHISQ.DIST.RT|x freedom|chi-square वितरण, दायाँ सिरा|The right tail of the chi-squared distribution
CHISQ.INV|probability freedom|chi-square वितरण का उलटा|The inverse of the chi-squared distribution
CHISQ.INV.RT|probability freedom|chi-square वितरण का उलटा, दायाँ सिरा|The inverse of its right tail
CHISQ.TEST|actual expected|chi-square जाँच: असल और अपेक्षित का मेल|The chi-squared test
BINOM.DIST|successes trials probability cumulative|binomial वितरण|The binomial distribution
BINOM.DIST.RANGE|trials probability successes successesTo?|इतनी से इतनी सफलताओं की संभावना|The chance of so many to so many successes
BINOM.INV|trials probability alpha|binomial वितरण का उलटा|The inverse of the binomial distribution
NEGBINOM.DIST|failures successes probability cumulative|negative binomial वितरण|The negative binomial distribution
HYPGEOM.DIST|sampleSuccesses sampleSize allSuccesses allSize cumulative|hypergeometric वितरण|The hypergeometric distribution
POISSON.DIST|x mean cumulative|Poisson वितरण|The Poisson distribution
EXPON.DIST|x lambda cumulative|घातीय वितरण|The exponential distribution
GAMMA.DIST|x alpha beta cumulative|gamma वितरण|The gamma distribution
GAMMA.INV|probability alpha beta|gamma वितरण का उलटा|The inverse of the gamma distribution
GAMMA|x|gamma फलन का मान|The gamma function
GAMMALN|x|gamma फलन का logarithm|The logarithm of the gamma function
GAMMALN.PRECISE|x|gamma फलन का logarithm|The logarithm of the gamma function
BETA.DIST|x alpha beta cumulative lower? upper?|beta वितरण|The beta distribution
BETA.INV|probability alpha beta lower? upper?|beta वितरण का उलटा|The inverse of the beta distribution
LOGNORM.DIST|x mean deviation cumulative|lognormal वितरण|The lognormal distribution
LOGNORM.INV|probability mean deviation|lognormal वितरण का उलटा|The inverse of the lognormal distribution
WEIBULL.DIST|x alpha beta cumulative|Weibull वितरण|The Weibull distribution
FISHER|x|Fisher का रूपांतर|The Fisher transformation
FISHERINV|y|Fisher के रूपांतर का उलटा|The inverse of the Fisher transformation
PERMUT|number chosen|इतनी चीज़ों में से इतनी क्रम से रखने के तरीक़े|In how many orders so many things can be put
PERMUTATIONA|number chosen|क्रम से रखने के तरीक़े, जब दोहराव हो सके|The same when a thing may come again
PROB|values probabilities lower upper?|मान इन सीमाओं के बीच होने की संभावना|The chance that a value lies between limits`,
  money: `
PMT|rate periods presentValue futureValue? paidWhen?|क़र्ज़ की हर महीने की किस्त (EMI)|The regular payment for a loan
IPMT|rate period periods presentValue futureValue? paidWhen?|एक किस्त में ब्याज का हिस्सा|The interest in one payment
PPMT|rate period periods presentValue futureValue? paidWhen?|एक किस्त में मूलधन का हिस्सा|The part of one payment that pays the loan back
CUMIPMT|rate periods presentValue startPeriod endPeriod paidWhen|इतनी से इतनी किस्त तक कुल ब्याज|The interest of several payments together
CUMPRINC|rate periods presentValue startPeriod endPeriod paidWhen|इतनी से इतनी किस्त तक चुकाया मूलधन|How much of the loan several payments pay back
FV|rate periods payment presentValue? paidWhen?|आगे जाकर कितनी रक़म बनेगी|What savings will be worth later
PV|rate periods payment futureValue? paidWhen?|आगे मिलने वाली रक़म की आज की क़ीमत|What later payments are worth today
NPER|rate payment presentValue futureValue? paidWhen?|कितनी किस्तें लगेंगी|How many payments it takes
RATE|periods payment presentValue futureValue? paidWhen? guess?|हर किस्त की ब्याज दर|The interest rate for each period
NPV|rate value+|आगे की आमदनी की आज की कुल क़ीमत|What payments to come are worth today, taken together
IRR|cashFlows guess?|निवेश पर मिलने वाली दर|The rate of return of an investment
XNPV|rate cashFlows dates|आज की क़ीमत, जब रक़में अलग-अलग तारीख़ पर हों|The same as NPV for payments on any dates
XIRR|cashFlows dates guess?|निवेश की दर, जब रक़में अलग-अलग तारीख़ पर हों|The rate of return for payments on any dates
MIRR|cashFlows financeRate reinvestRate|निवेश की दर, क़र्ज़ और दोबारा निवेश के ब्याज समेत|The rate of return with the interest of loan and reinvestment
EFFECT|nominalRate perYear|साल की असली ब्याज दर|The real yearly interest rate
NOMINAL|effectiveRate perYear|साल की नाम की ब्याज दर|The nominal yearly interest rate
RRI|periods presentValue futureValue|इतने समय में बढ़ने की बराबर दर|The rate at which an investment grows
PDURATION|rate presentValue futureValue|रक़म इतनी होने में कितना समय|How long an investment takes to grow to an amount
FVSCHEDULE|presentValue rates|बदलती दरों के साथ आगे की रक़म|A later value with changing rates
ISPMT|rate period periods presentValue|बराबर मूलधन वाली किस्त में ब्याज|The interest of a loan paid back in equal parts
SLN|cost salvage life|हर साल बराबर घिसावट (depreciation)|Depreciation, the same each year
SYD|cost salvage life period|सालों के जोड़ से घिसावट|Depreciation by the sum of the years
DB|cost salvage life period firstYearMonths?|घटती रक़म पर घिसावट|Depreciation on the declining balance
DDB|cost salvage life period factor?|दुगनी घटती रक़म पर घिसावट|Depreciation on the double-declining balance
VDB|cost salvage life startPeriod endPeriod factor? noSwitch?|किसी भी समय की घिसावट|Depreciation of any part of the time
AMORDEGRC|cost purchased firstPeriod salvage period rate dayCount?|घिसावट, फ़्रांस के नियम से, गुणक के साथ|French depreciation with a coefficient
AMORLINC|cost purchased firstPeriod salvage period rate dayCount?|घिसावट, फ़्रांस के नियम से|French depreciation
PRICE|settlement maturity rate yearlyYield redemption frequency dayCount?|100 के bond की क़ीमत|The price of a bond per 100
PRICEDISC|settlement maturity discount redemption dayCount?|छूट पर बिके bond की क़ीमत|The price of a discounted bond per 100
PRICEMAT|settlement maturity issue rate yearlyYield dayCount?|आख़िर में ब्याज देने वाले bond की क़ीमत|The price of a bond that pays its interest at the end
YIELD|settlement maturity rate price redemption frequency dayCount?|bond से मिलने वाली दर|The yield of a bond
YIELDDISC|settlement maturity price redemption dayCount?|छूट पर बिके bond की दर|The yield of a discounted bond
YIELDMAT|settlement maturity issue rate price dayCount?|आख़िर में ब्याज देने वाले bond की दर|The yield of a bond that pays its interest at the end
DISC|settlement maturity price redemption dayCount?|bond पर छूट की दर|The discount rate of a bond
INTRATE|settlement maturity investment redemption dayCount?|पूरे पैसे लगे bond की ब्याज दर|The interest rate of a fully invested bond
RECEIVED|settlement maturity investment discount dayCount?|bond पूरा होने पर मिलने वाली रक़म|What a bond pays at the end
ACCRINT|issue firstInterest settlement rate par frequency dayCount? fromIssue?|समय-समय पर ब्याज देने वाले bond का जमा ब्याज|The interest that has grown on a bond
ACCRINTM|issue settlement rate par dayCount?|आख़िर में ब्याज देने वाले bond का जमा ब्याज|The same for a bond that pays at the end
DURATION|settlement maturity rate yearlyYield frequency dayCount?|bond की औसत अवधि (Macaulay)|The duration of a bond
MDURATION|settlement maturity rate yearlyYield frequency dayCount?|bond की सुधरी हुई अवधि|The modified duration of a bond
COUPDAYBS|settlement maturity frequency dayCount?|पिछले ब्याज से ख़रीद तक के दिन|Days from the last coupon to the purchase
COUPDAYS|settlement maturity frequency dayCount?|ख़रीद वाली ब्याज अवधि के दिन|Days in the coupon period of the purchase
COUPDAYSNC|settlement maturity frequency dayCount?|ख़रीद से अगले ब्याज तक के दिन|Days from the purchase to the next coupon
COUPNCD|settlement maturity frequency dayCount?|अगले ब्याज की तारीख़|The date of the next coupon
COUPPCD|settlement maturity frequency dayCount?|पिछले ब्याज की तारीख़|The date of the last coupon
COUPNUM|settlement maturity frequency dayCount?|कितनी बार ब्याज मिलना बाकी है|How many coupons are still to come
ODDFPRICE|settlement maturity issue firstInterest rate yearlyYield redemption frequency dayCount?|bond की क़ीमत, जब पहली अवधि अलग हो|The price of a bond with an odd first period
ODDFYIELD|settlement maturity issue firstInterest rate price redemption frequency dayCount?|bond की दर, जब पहली अवधि अलग हो|The yield of a bond with an odd first period
ODDLPRICE|settlement maturity lastInterest rate yearlyYield redemption frequency dayCount?|bond की क़ीमत, जब आख़िरी अवधि अलग हो|The price of a bond with an odd last period
ODDLYIELD|settlement maturity lastInterest rate price redemption frequency dayCount?|bond की दर, जब आख़िरी अवधि अलग हो|The yield of a bond with an odd last period
TBILLEQ|settlement maturity discount|treasury bill की bond जैसी दर|The yield of a treasury bill, as for a bond
TBILLPRICE|settlement maturity discount|100 के treasury bill की क़ीमत|The price of a treasury bill per 100
TBILLYIELD|settlement maturity price|treasury bill की दर|The yield of a treasury bill
DOLLARDE|number fraction|भिन्न में लिखी क़ीमत को दशमलव में|A price written as a fraction in decimals
DOLLARFR|number fraction|दशमलव की क़ीमत को भिन्न में|A price in decimals as a fraction`,
  information: `
ISBLANK|value|क्या सेल ख़ाली है|Whether a cell is empty
ISNUMBER|value|क्या यह संख्या है|Whether it is a number
ISTEXT|value|क्या यह टेक्स्ट है|Whether it is a text
ISNONTEXT|value|क्या यह टेक्स्ट नहीं है|Whether it is anything but a text
ISLOGICAL|value|क्या यह TRUE या FALSE है|Whether it is TRUE or FALSE
ISERROR|value|क्या यह कोई ग़लती है|Whether it is an error
ISERR|value|क्या यह #N/A के सिवा कोई ग़लती है|Whether it is an error other than #N/A
ISNA|value|क्या यह #N/A है|Whether it is #N/A
ISEVEN|number|क्या संख्या सम है|Whether a number is even
ISODD|number|क्या संख्या विषम है|Whether a number is odd
ISFORMULA|cell|क्या सेल में फ़ॉर्मूला है|Whether a cell has a formula
ISREF|value|क्या यह किसी सेल का पता है|Whether it refers to a cell
ERROR.TYPE|value|ग़लती का नंबर|The number of an error
TYPE|value|मान किस तरह का है: 1 संख्या, 2 टेक्स्ट, 4 TRUE/FALSE, 16 ग़लती, 64 सूची|What kind of value it is
N|value|मान को संख्या बनाना|Turns a value into a number
NA||ग़लती #N/A|The error #N/A
CELL|about cell?|सेल के बारे में जानकारी, जैसे पता या चौड़ाई|Something about a cell, like its place or width
SHEET|value?|शीट का नंबर|The number of a sheet
SHEETS|cells?|कितनी शीटें हैं|How many sheets there are`,
  database: `
DSUM|table field conditions|शर्तों पर खरी पंक्तियों का जोड़|Adds the rows that meet the conditions
DAVERAGE|table field conditions|शर्तों पर खरी पंक्तियों का औसत|The average of the rows that meet the conditions
DCOUNT|table field conditions|शर्तों पर खरी पंक्तियों में संख्याएँ गिनना|Counts the numbers in the rows that meet the conditions
DCOUNTA|table field conditions|शर्तों पर खरी पंक्तियों में भरी सेलें गिनना|Counts the filled cells in the rows that meet the conditions
DGET|table field conditions|शर्तों पर खरी एक पंक्ति का मान|The value of the one row that meets the conditions
DMAX|table field conditions|शर्तों पर खरी पंक्तियों में सबसे बड़ी|The largest in the rows that meet the conditions
DMIN|table field conditions|शर्तों पर खरी पंक्तियों में सबसे छोटी|The smallest in the rows that meet the conditions
DPRODUCT|table field conditions|शर्तों पर खरी पंक्तियों का गुणा|Multiplies the rows that meet the conditions
DSTDEV|table field conditions|मानक विचलन, नमूने से|Their standard deviation, from a sample
DSTDEVP|table field conditions|मानक विचलन, सब से|Their standard deviation
DVAR|table field conditions|प्रसरण, नमूने से|Their variance, from a sample
DVARP|table field conditions|प्रसरण, सब से|Their variance`,
  engineering: `
CONVERT|number fromUnit toUnit|एक माप से दूसरे में, जैसे "km" से "m"|From one unit to another, like "km" to "m"
BIN2DEC|number|binary से दशमलव|Binary to decimal
BIN2HEX|number places?|binary से hexadecimal|Binary to hexadecimal
BIN2OCT|number places?|binary से octal|Binary to octal
DEC2BIN|number places?|दशमलव से binary|Decimal to binary
DEC2HEX|number places?|दशमलव से hexadecimal|Decimal to hexadecimal
DEC2OCT|number places?|दशमलव से octal|Decimal to octal
HEX2BIN|number places?|hexadecimal से binary|Hexadecimal to binary
HEX2DEC|number|hexadecimal से दशमलव|Hexadecimal to decimal
HEX2OCT|number places?|hexadecimal से octal|Hexadecimal to octal
OCT2BIN|number places?|octal से binary|Octal to binary
OCT2DEC|number|octal से दशमलव|Octal to decimal
OCT2HEX|number places?|octal से hexadecimal|Octal to hexadecimal
BITAND|number otherNumber|bit का AND|AND of the bits
BITOR|number otherNumber|bit का OR|OR of the bits
BITXOR|number otherNumber|bit का XOR|XOR of the bits
BITLSHIFT|number shift|bit बाएँ खिसकाना|Moves the bits to the left
BITRSHIFT|number shift|bit दाएँ खिसकाना|Moves the bits to the right
DELTA|number otherNumber?|दोनों बराबर हों तो 1, नहीं तो 0|1 when both are the same, otherwise 0
GESTEP|number limit?|सीमा तक पहुँचे तो 1, नहीं तो 0|1 from a limit on, below it 0
COMPLEX|real imaginary suffix?|complex संख्या बनाना|Makes a complex number
IMREAL|complex|complex संख्या का असली हिस्सा|The real part
IMAGINARY|complex|complex संख्या का काल्पनिक हिस्सा|The imaginary part
IMABS|complex|complex संख्या की लंबाई|The absolute value of a complex number
IMARGUMENT|complex|complex संख्या का कोण|The angle of a complex number
IMCONJUGATE|complex|complex संख्या का conjugate|The conjugate
IMSUM|complex+|complex संख्याओं का जोड़|Adds complex numbers
IMSUB|complex otherComplex|complex संख्याओं का अंतर|Subtracts complex numbers
IMPRODUCT|complex+|complex संख्याओं का गुणा|Multiplies complex numbers
IMDIV|complex otherComplex|complex संख्याओं का भाग|Divides complex numbers
IMPOWER|complex power|complex संख्या की घात|A complex number raised to a power
IMSQRT|complex|complex संख्या का वर्गमूल|The square root of a complex number
IMEXP|complex|complex संख्या का exponential|The exponential of a complex number
IMLN|complex|complex संख्या का natural logarithm|The natural logarithm of a complex number
IMLOG10|complex|complex संख्या का logarithm, आधार 10|Its logarithm to the base 10
IMLOG2|complex|complex संख्या का logarithm, आधार 2|Its logarithm to the base 2
IMSIN|complex|complex संख्या का sine|The sine of a complex number
IMCOS|complex|complex संख्या का cosine|The cosine of a complex number
IMTAN|complex|complex संख्या का tangent|The tangent of a complex number
IMCOT|complex|complex संख्या का cotangent|The cotangent of a complex number
IMSEC|complex|complex संख्या का secant|The secant of a complex number
IMCSC|complex|complex संख्या का cosecant|The cosecant of a complex number
IMSINH|complex|complex संख्या का hyperbolic sine|The hyperbolic sine of a complex number
IMCOSH|complex|complex संख्या का hyperbolic cosine|The hyperbolic cosine of a complex number
IMSECH|complex|complex संख्या का hyperbolic secant|The hyperbolic secant of a complex number
IMCSCH|complex|complex संख्या का hyperbolic cosecant|The hyperbolic cosecant of a complex number
BESSELI|x bessel|Bessel फलन I|The Bessel function I
BESSELJ|x bessel|Bessel फलन J|The Bessel function J
BESSELK|x bessel|Bessel फलन K|The Bessel function K
BESSELY|x bessel|Bessel फलन Y|The Bessel function Y
ERF|lower upper?|error फलन, इन सीमाओं के बीच|The error function between limits
ERF.PRECISE|x|error फलन, 0 से x तक|The error function from 0 to x
ERFC|x|error फलन, x से अनंत तक|The error function from x on
ERFC.PRECISE|x|error फलन, x से अनंत तक|The error function from x on`,
  old: `
CONCATENATE|text+|टेक्स्ट जोड़ना (नया: CONCAT)|Joins texts together (now CONCAT)
RANK|number cells order?|सूची में स्थान (नया: RANK.EQ)|The place in a list (now RANK.EQ)
STDEV|number+|मानक विचलन, नमूने से (नया: STDEV.S)|The standard deviation from a sample (now STDEV.S)
STDEVP|number+|मानक विचलन, सब से (नया: STDEV.P)|The standard deviation (now STDEV.P)
VAR|number+|प्रसरण, नमूने से (नया: VAR.S)|The variance from a sample (now VAR.S)
VARP|number+|प्रसरण, सब से (नया: VAR.P)|The variance (now VAR.P)
MODE|number+|सबसे ज़्यादा बार आने वाली (नया: MODE.SNGL)|The number that comes most often (now MODE.SNGL)
CEILING|number multiple|ऊपर के गुणज तक गोल (नया: CEILING.MATH)|Rounds up to a multiple (now CEILING.MATH)
FLOOR|number multiple|नीचे के गुणज तक गोल (नया: FLOOR.MATH)|Rounds down to a multiple (now FLOOR.MATH)
FORECAST|x knownY knownX|सीधी रेखा से अनुमान (नया: FORECAST.LINEAR)|A value further along the line (now FORECAST.LINEAR)
PERCENTILE|cells part|इतने प्रतिशत वाला मान (नया: PERCENTILE.INC)|A percentile (now PERCENTILE.INC)
PERCENTRANK|cells x digits?|मान कितने प्रतिशत पर है (नया: PERCENTRANK.INC)|At which percentage a value is (now PERCENTRANK.INC)
QUARTILE|cells quarter|चौथाई का मान (नया: QUARTILE.INC)|A quartile (now QUARTILE.INC)
COVAR|firstCells secondCells|सहप्रसरण (नया: COVARIANCE.P)|The covariance (now COVARIANCE.P)
CONFIDENCE|alpha deviation size|औसत का भरोसे वाला दायरा (नया: CONFIDENCE.NORM)|How sure a mean is (now CONFIDENCE.NORM)
NORMDIST|x mean deviation cumulative|normal वितरण (नया: NORM.DIST)|The normal distribution (now NORM.DIST)
NORMINV|probability mean deviation|normal वितरण का उलटा (नया: NORM.INV)|Its inverse (now NORM.INV)
NORMSDIST|z|मानक normal वितरण (नया: NORM.S.DIST)|The standard normal distribution (now NORM.S.DIST)
NORMSINV|probability|मानक normal का उलटा (नया: NORM.S.INV)|Its inverse (now NORM.S.INV)
TDIST|x freedom tails|t वितरण (नया: T.DIST.2T, T.DIST.RT)|The t distribution (now T.DIST.2T and T.DIST.RT)
TINV|probability freedom|t वितरण का उलटा (नया: T.INV.2T)|Its inverse (now T.INV.2T)
TTEST|firstCells secondCells tails testKind|t जाँच (नया: T.TEST)|The t test (now T.TEST)
ZTEST|cells x deviation?|z जाँच (नया: Z.TEST)|The z test (now Z.TEST)
FDIST|x freedom1 freedom2|F वितरण, दायाँ सिरा (नया: F.DIST.RT)|The right tail of the F distribution (now F.DIST.RT)
FINV|probability freedom1 freedom2|F वितरण का उलटा (नया: F.INV.RT)|Its inverse (now F.INV.RT)
FTEST|firstCells secondCells|F जाँच (नया: F.TEST)|The F test (now F.TEST)
CHIDIST|x freedom|chi-square वितरण (नया: CHISQ.DIST.RT)|The chi-squared distribution (now CHISQ.DIST.RT)
CHIINV|probability freedom|chi-square का उलटा (नया: CHISQ.INV.RT)|Its inverse (now CHISQ.INV.RT)
CHITEST|actual expected|chi-square जाँच (नया: CHISQ.TEST)|The chi-squared test (now CHISQ.TEST)
BINOMDIST|successes trials probability cumulative|binomial वितरण (नया: BINOM.DIST)|The binomial distribution (now BINOM.DIST)
CRITBINOM|trials probability alpha|binomial का उलटा (नया: BINOM.INV)|Its inverse (now BINOM.INV)
NEGBINOMDIST|failures successes probability|negative binomial (नया: NEGBINOM.DIST)|The negative binomial distribution (now NEGBINOM.DIST)
HYPGEOMDIST|sampleSuccesses sampleSize allSuccesses allSize|hypergeometric (नया: HYPGEOM.DIST)|The hypergeometric distribution (now HYPGEOM.DIST)
POISSON|x mean cumulative|Poisson वितरण (नया: POISSON.DIST)|The Poisson distribution (now POISSON.DIST)
EXPONDIST|x lambda cumulative|घातीय वितरण (नया: EXPON.DIST)|The exponential distribution (now EXPON.DIST)
GAMMADIST|x alpha beta cumulative|gamma वितरण (नया: GAMMA.DIST)|The gamma distribution (now GAMMA.DIST)
GAMMAINV|probability alpha beta|gamma का उलटा (नया: GAMMA.INV)|Its inverse (now GAMMA.INV)
BETADIST|x alpha beta lower? upper?|beta वितरण (नया: BETA.DIST)|The beta distribution (now BETA.DIST)
BETAINV|probability alpha beta lower? upper?|beta का उलटा (नया: BETA.INV)|Its inverse (now BETA.INV)
LOGNORMDIST|x mean deviation|lognormal वितरण (नया: LOGNORM.DIST)|The lognormal distribution (now LOGNORM.DIST)
LOGINV|probability mean deviation|lognormal का उलटा (नया: LOGNORM.INV)|Its inverse (now LOGNORM.INV)
WEIBULL|x alpha beta cumulative|Weibull वितरण (नया: WEIBULL.DIST)|The Weibull distribution (now WEIBULL.DIST)`,
};

/** What a function takes. */
const WORDS = `
number|संख्या|Number
otherNumber|दूसरी संख्या|Second number
value|मान|Value
values|मान वाली सेलें|Cells with the values
text|टेक्स्ट|Text
otherText|दूसरा टेक्स्ट|Second text
oldText|पुराना टेक्स्ट|Old text
newText|नया टेक्स्ट|New text
shownText|दिखने वाले शब्द|Words to show
wanted|क्या ढूँढना है|What to look for
from|किस अक्षर से|From which character
count|कितने अक्षर|How many characters
which|कौन-सी बार वाला|Which one of them
times|कितनी बार|How many times
separator|बीच का चिह्न|Sign between them
columnSeparator|कॉलम तोड़ने का चिह्न|Sign between columns
rowSeparator|पंक्ति तोड़ने का चिह्न|Sign between rows
skipEmpty|ख़ाली छोड़ें (TRUE या FALSE)|Leave out empty ones (TRUE or FALSE)
pattern|नमूना (regex)|Pattern (regex)
returnMode|क्या चाहिए: 0 पहला, 1 सब, 2 हिस्से|What to give: 0 the first, 1 all, 2 its groups
caseMode|बड़े-छोटे अक्षर: 0 अलग, 1 एक जैसे|Capitals: 0 count, 1 do not count
toEnd|आख़िर को भी चिह्न मानें: 0 नहीं, 1 हाँ|Take the end as the sign: 0 no, 1 yes
decimalSign|दशमलव का चिह्न|Decimal sign
groupSign|हज़ार का चिह्न|Thousands sign
format|रूप, जैसे "0.00" या "dd-mm-yyyy"|Format, like "0.00" or "dd-mm-yyyy"
noCommas|कॉमा न लगाएँ (TRUE या FALSE)|No commas (TRUE or FALSE)
code|कोड|Code
form|रूप (0 साधारण)|Form (0 is the usual one)
cells|सेलें|Cells
cell|सेल|Cell
firstCells|पहली सेलें|First cells
secondCells|दूसरी सेलें|Second cells
condition|शर्त, जैसे ">5" या "चाय"|Condition, like ">5" or "tea"
sumCells|किसका जोड़|Cells to add
averageCells|किसका औसत|Cells for the average
maxCells|किसमें सबसे बड़ी|Cells for the largest
minCells|किसमें सबसे छोटी|Cells for the smallest
resultCells|जवाब वाली सेलें|Cells with the answers
byCells|किसके क्रम से|In the order of
test|शर्त, जैसे A1>5|Condition, like A1>5
then|सही होने पर|If it is true
else|सही न होने पर|If it is not true
otherwise|नहीं तो|Otherwise
case|जब यह हो|When it is
result|तो यह|Then this
functionNumber|हिसाब का नंबर: 1 औसत, 2 गिनती, 4 सबसे बड़ी, 5 सबसे छोटी, 9 जोड़|Number of the function: 1 average, 2 count, 4 largest, 5 smallest, 9 sum
skipWhat|क्या छोड़ना है: 5 छिपी पंक्तियाँ, 6 ग़लतियाँ, 7 दोनों|What to leave out: 5 hidden rows, 6 errors, 7 both
skipCells|क्या छोड़ना है: 1 ख़ाली, 2 ग़लतियाँ, 3 दोनों|What to leave out: 1 empty ones, 2 errors, 3 both
divisor|किससे भाग|Divide by
power|घात|Power
base|आधार|Base
digits|दशमलव के बाद अंक|Decimals
places|कम से कम इतने अंक|At least so many digits
multiple|किसका गुणज|Multiple of
negativeMode|ऋण संख्या शून्य से दूर (1)|Negative numbers away from zero (1)
chosen|कितनी चुननी हैं|How many are chosen
least|कम से कम|At least
most|ज़्यादा से ज़्यादा|At most
whole|पूरी संख्याएँ (TRUE या FALSE)|Whole numbers (TRUE or FALSE)
rows|कितनी पंक्तियाँ|How many rows
columns|कितने कॉलम|How many columns
first|पहली संख्या|First number
stepBy|हर बार कितना बढ़े|Step
x|x|x
y|y|y
z|z|z
firstPower|पहली घात|First power
coefficients|गुणांक|Coefficients
angle|कोण (radian में)|Angle in radians
degrees|कोण (डिग्री में)|Angle in degrees
size|कितने|How many
year|साल|Year
month|महीना|Month
day|दिन|Day
hour|घंटा|Hour
minute|मिनट|Minute
second|सेकंड|Second
date|तारीख़|Date
dates|तारीख़ वाली सेलें|Cells with the dates
time|समय|Time
startDate|शुरू की तारीख़|First date
endDate|आख़िरी तारीख़|Last date
months|कितने महीने|How many months
days|कितने दिन|How many days
holidays|छुट्टियों की तारीख़ें|Dates of holidays
weekend|हफ़्ते की छुट्टी: 1 शनि-रवि, 11 सिर्फ़ रवि|Weekend: 1 Saturday and Sunday, 11 only Sunday
weekStart|हफ़्ता कब शुरू: 1 रविवार, 2 सोमवार|The week begins: 1 on Sunday, 2 on Monday
dateUnit|"y" साल, "m" महीने, "d" दिन|"y" years, "m" months, "d" days
european|यूरोप का तरीक़ा (TRUE या FALSE)|The European way (TRUE or FALSE)
dayCount|दिन गिनने का तरीक़ा: 0 30/360, 1 असली, 3 365|How to count days: 0 30/360, 1 as they are, 3 365
rowNumber|कौन-सी पंक्ति (नंबर)|Which row (its number)
columnNumber|कौन-सा कॉलम (नंबर)|Which column (its number)
approximate|ठीक वही (FALSE) या मिलता-जुलता (TRUE)|Exactly this (FALSE) or near it (TRUE)
matchKind|0 ठीक वही, 1 उससे छोटा, -1 उससे बड़ा|0 exactly this, 1 the next smaller, -1 the next larger
matchMode|0 ठीक वही, -1 उससे छोटा, 1 उससे बड़ा, 2 * और ? के साथ|0 exactly this, -1 the next smaller, 1 the next larger, 2 with * and ?
searchMode|1 पहले से, -1 आख़िर से|1 from the first, -1 from the last
area|कौन-सा हिस्सा|Which area
keepIf|कौन-सी रखनी हैं, जैसे B2:B9>5|Which to keep, like B2:B9>5
sortColumn|किस कॉलम से (नंबर)|By which column (its number)
order|1 छोटे से बड़ा, -1 बड़े से छोटा|1 smallest first, -1 largest first
byColumns|कॉलम के हिसाब से (TRUE या FALSE)|By columns (TRUE or FALSE)
onlyOnce|जो एक ही बार आए (TRUE या FALSE)|Only those that come once (TRUE or FALSE)
rowCount|कितनी पंक्तियाँ (ऋण: आख़िर से)|How many rows (negative: from the end)
columnCount|कितने कॉलम (ऋण: आख़िर से)|How many columns (negative: from the end)
column|कॉलम|Column
row|पंक्ति|Row
fillWith|ख़ाली जगह में क्या|What to put into empty ones
perLine|एक लाइन में कितने|How many in a line
down|कितनी पंक्तियाँ नीचे|How many rows down
across|कितने कॉलम दाएँ|How many columns to the right
height|कितनी पंक्तियाँ ऊँची|How many rows high
width|कितने कॉलम चौड़ी|How many columns wide
address|पता|Address
a1Style|A1 वाला पता (TRUE या FALSE)|Names like A1 (TRUE or FALSE)
absKind|$ के चिह्न: 1 दोनों, 4 कोई नहीं|Signs $: 1 both, 4 none
sheet|शीट का नाम|Name of the sheet
dataField|मान वाला फ़ील्ड|Field with the values
pivotCell|pivot table की कोई सेल|A cell of the pivot table
field|फ़ील्ड (कॉलम का नाम)|Field (name of the column)
item|फ़ील्ड का मान|Item of the field
table|पूरी टेबल, शीर्षक समेत|The whole table with its heads
conditions|शर्तों वाली सेलें|Cells with the conditions
rank|कितने नंबर वाली|Which one in the order
part|हिस्सा (0 से 1)|Part (0 to 1)
quarter|चौथाई (0 से 4)|Quarter (0 to 4)
limits|दायरों की सीमाएँ|Limits of the ranges
knownY|जाने हुए y|Known y
knownX|जाने हुए x|Known x
newX|नए x|New x
hasConstant|कटान निकालें (TRUE या FALSE)|Work out where it meets the axis (TRUE or FALSE)
withStatistics|बाकी आँकड़े भी (TRUE या FALSE)|More statistics (TRUE or FALSE)
targetDate|किस तारीख़ का अनुमान|Date of the forecast
timeline|तारीख़ों वाली सेलें|Cells with the dates
season|कितने समय बाद दोहराव|Length of a season
fillGaps|छूटे मान: 1 बीच का, 0 शून्य|Missing values: 1 between the others, 0 zero
sameTime|एक ही तारीख़ के कई मान: 1 औसत|Several values on one date: 1 their average
level|भरोसा (0 से 1)|How sure (0 to 1)
statistic|कौन-सा आँकड़ा (1 से 8)|Which number (1 to 8)
mean|औसत|Mean
deviation|मानक विचलन|Standard deviation
cumulative|यहाँ तक का जोड़ (TRUE) या यहीं का (FALSE)|Up to here (TRUE) or just here (FALSE)
probability|संभावना (0 से 1)|Probability (0 to 1)
probabilities|संभावनाओं वाली सेलें|Cells with the probabilities
freedom|degrees of freedom|Degrees of freedom
freedom1|degrees of freedom, ऊपर|Degrees of freedom above
freedom2|degrees of freedom, नीचे|Degrees of freedom below
tails|कितने सिरे: 1 या 2|Tails: 1 or 2
testKind|1 जोड़ों में, 2 बराबर फैलाव, 3 अलग फैलाव|1 in pairs, 2 equal variances, 3 different variances
actual|असली मान|Actual values
expected|अपेक्षित मान|Expected values
successes|कितनी सफलताएँ|Successes
successesTo|यहाँ तक की सफलताएँ|Up to so many successes
failures|कितनी असफलताएँ|Failures
trials|कितनी कोशिशें|Trials
sampleSuccesses|नमूने में सफलताएँ|Successes in the sample
sampleSize|नमूना कितना बड़ा|Size of the sample
allSuccesses|कुल सफलताएँ|Successes in all
allSize|कुल कितने|Size of all
alpha|alpha|Alpha
beta|beta|Beta
lambda|lambda|Lambda
lower|नीचे की सीमा|Lower limit
upper|ऊपर की सीमा|Upper limit
rate|ब्याज दर (हर अवधि की)|Interest rate (for each period)
rates|दरों वाली सेलें|Cells with the rates
periods|कुल कितनी किस्तें|How many payments in all
period|कौन-सी किस्त या अवधि|Which period
startPeriod|पहली अवधि|First period
endPeriod|आख़िरी अवधि|Last period
payment|हर बार की रक़म|Payment each time
presentValue|आज की रक़म (क़र्ज़)|Amount today (the loan)
futureValue|आख़िर में रक़म|Amount at the end
paidWhen|0 अवधि के आख़िर में, 1 शुरू में|0 at the end of a period, 1 at its start
guess|अंदाज़ा|A guess
cashFlows|रक़मों वाली सेलें|Cells with the amounts
financeRate|क़र्ज़ की दर|Rate of the loan
reinvestRate|दोबारा निवेश की दर|Rate of the reinvestment
nominalRate|नाम की सालाना दर|Nominal rate
effectiveRate|असली सालाना दर|Effective rate
perYear|साल में कितनी बार|How many times a year
cost|शुरू की क़ीमत|Cost
salvage|आख़िर की क़ीमत|Value at the end
life|कितने साल चलेगी|Years of use
firstYearMonths|पहले साल के महीने|Months of the first year
factor|कितनी तेज़ी से (2 = दुगनी)|How fast (2 is double)
noSwitch|सीधे तरीक़े पर न जाएँ (TRUE या FALSE)|Do not change to equal parts (TRUE or FALSE)
purchased|ख़रीद की तारीख़|Date of the purchase
firstPeriod|पहली अवधि का आख़िरी दिन|End of the first period
settlement|ख़रीद की तारीख़|Date of the purchase
maturity|पूरा होने की तारीख़|Date of maturity
issue|जारी होने की तारीख़|Date of issue
firstInterest|पहले ब्याज की तारीख़|Date of the first interest
lastInterest|आख़िरी ब्याज की तारीख़|Date of the last interest
yearlyYield|सालाना कमाई की दर|Yearly yield
redemption|100 पर मिलने वाली रक़म|Redemption per 100
price|100 की क़ीमत|Price per 100
par|अंकित मूल्य|Par value
frequency|साल में कितनी बार ब्याज: 1, 2 या 4|Interest per year: 1, 2 or 4 times
discount|छूट की दर|Discount rate
investment|लगाई रक़म|Amount invested
fromIssue|जारी होने से गिनें (TRUE या FALSE)|Count from the issue (TRUE or FALSE)
fraction|भिन्न का हर|Denominator of the fraction
about|क्या जानना है, जैसे "address"|What to know, like "address"
fromUnit|इस माप से, जैसे "km"|From this unit, like "km"
toUnit|इस माप में, जैसे "m"|To this unit, like "m"
shift|कितने bit|How many bits
limit|सीमा|Limit
real|असली हिस्सा|Real part
imaginary|काल्पनिक हिस्सा|Imaginary part
suffix|"i" या "j"|"i" or "j"
complex|complex संख्या|Complex number
otherComplex|दूसरी complex संख्या|Second complex number
bessel|order|Order`;

const linesOf = (block) => block.trim().split('\n').map((line) => line.split('|'));

/** By its name each function: {name, kind, takes, hi, en}. takes: see above */
export const functions = Object.fromEntries(Object.entries(KINDS).flatMap(([kind, block]) => linesOf(block).map(([name, takes, hi, en]) => [name, { name, kind, takes, hi, en }])));

export const functionKinds = Object.keys(KINDS);

export const words = Object.fromEntries(linesOf(WORDS).map(([word, hi, en]) => [word, { hi, en }]));
