export interface FormulaExample {
  formula: string;
  result: string;
  explanation: string;
}

export interface Formula {
  name: string;
  syntax: string;
  category: 'Lookup & Reference' | 'Logical' | 'Text' | 'Math & Trig' | 'Statistical' | 'Date & Time' | 'Information' | 'Array & Dynamic' | 'Financial';
  shortDescription: string;
  longDescription: string;
  examples: FormulaExample[];
  keywords: string[];
  link?: string;
}

export const formulas: Formula[] = [
  {
    "name": "XLOOKUP",
    "syntax": "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])",
    "category": "Lookup & Reference",
    "shortDescription": "Searches a range or an array, and returns an item corresponding to the first match it finds. If a match doesn't exist, then XLOOKUP can return the closest (approximate) match.",
    "longDescription": "XLOOKUP is the modern and highly versatile replacement for VLOOKUP and HLOOKUP. It works in any direction (left, right, up, down), defaults to an exact match, allows search-mode configuration (first-to-last or last-to-first), and handles error messages natively without wrapping in IFERROR.",
    "examples": [
      {
        "formula": "=XLOOKUP(\"Apple\", A2:A10, B2:B10)",
        "result": "$1.50",
        "explanation": "Looks up 'Apple' in the range A2:A10 and returns the corresponding price from B2:B10."
      },
      {
        "formula": "=XLOOKUP(\"Orange\", A2:A10, B2:B10, \"Not Found\")",
        "result": "Not Found",
        "explanation": "Looks up 'Orange'. If not found in the product column, returns 'Not Found' instead of an error."
      }
    ],
    "keywords": [
      "search",
      "find",
      "lookup",
      "retrieve",
      "vlookup",
      "hlookup",
      "exact",
      "approximate",
      "match",
      "vertical",
      "horizontal",
      "table"
    ],
    "link": "https://support.microsoft.com/en-us/office/xlookup-function-b7fd680e-6d10-43e6-84f9-88eae8bf5929"
  },
  {
    "name": "VLOOKUP",
    "syntax": "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
    "category": "Lookup & Reference",
    "shortDescription": "Searches for a value in the first column of a table array and returns a value in the same row from another column in the table.",
    "longDescription": "VLOOKUP (Vertical Lookup) searches for a value in the leftmost column of a table and retrieves data from a specified column to its right. While widely used, it is limited because it cannot look left and can break when columns are inserted or deleted.",
    "examples": [
      {
        "formula": "=VLOOKUP(104, A2:D10, 3, FALSE)",
        "result": "John Doe",
        "explanation": "Finds the ID 104 in column A, and returns the value from the 3rd column (Name) in the same row. FALSE specifies an exact match."
      }
    ],
    "keywords": [
      "search",
      "find",
      "vertical lookup",
      "match",
      "column",
      "table",
      "retrieve"
    ],
    "link": "https://support.microsoft.com/en-us/office/vlookup-function-0bbc8083-26fe-4963-8ab8-93a18ad188a1"
  },
  {
    "name": "HLOOKUP",
    "syntax": "HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])",
    "category": "Lookup & Reference",
    "shortDescription": "Searches for a value in the top row of a table or an array of values, and then returns a value in the same column from a row you specify.",
    "longDescription": "HLOOKUP (Horizontal Lookup) works exactly like VLOOKUP but is designed for horizontal tables where categories are arranged across rows rather than columns. It searches the top row and retrieves values from lower rows.",
    "examples": [
      {
        "formula": "=HLOOKUP(\"Sales\", A1:G10, 3, FALSE)",
        "result": "$45,000",
        "explanation": "Finds the header 'Sales' in the top row (A1:G1), and returns the value from the 3rd row in the matching column."
      }
    ],
    "keywords": [
      "horizontal lookup",
      "row lookup",
      "search row",
      "horizontal",
      "table query",
      "transpose search"
    ],
    "link": "https://support.microsoft.com/en-us/office/hlookup-function-a3034eec-b719-4ba3-bb65-e1ad662ed95f"
  },
  {
    "name": "INDEX",
    "syntax": "INDEX(array, row_num, [column_num])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a value or reference of the cell at the intersection of a particular row and column in a given range.",
    "longDescription": "INDEX returns the value of a cell within a grid based on its row and column offset. It is commonly paired with the MATCH function to perform fast, dynamic lookups in any direction, serving as a robust alternative to VLOOKUP.",
    "examples": [
      {
        "formula": "=INDEX(B2:B10, 5)",
        "result": "$45.00",
        "explanation": "Returns the value from the 5th cell in the single-column range B2:B10."
      },
      {
        "formula": "=INDEX(A2:C10, 3, 2)",
        "result": "Marketing",
        "explanation": "Returns the value at the intersection of the 3rd row and 2nd column in table A2:C10."
      }
    ],
    "keywords": [
      "retrieve",
      "position",
      "index match",
      "coordinate",
      "row",
      "column",
      "array",
      "offset"
    ],
    "link": "https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd"
  },
  {
    "name": "MATCH",
    "syntax": "MATCH(lookup_value, lookup_array, [match_type])",
    "category": "Lookup & Reference",
    "shortDescription": "Searches for a specified item in a range of cells, and then returns the relative position of that item in the range.",
    "longDescription": "MATCH locates the position (index number) of an item in a single row or column. It doesn't return the item itself; instead, it returns its index (e.g., 3 if it's the third item). It is almost always combined with INDEX to fetch the actual value.",
    "examples": [
      {
        "formula": "=MATCH(\"Banana\", A2:A10, 0)",
        "result": "3",
        "explanation": "Searches for 'Banana' in range A2:A10 and returns its relative position. 0 specifies an exact match."
      }
    ],
    "keywords": [
      "position",
      "find position",
      "locate",
      "search index",
      "index match",
      "row index"
    ],
    "link": "https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a"
  },
  {
    "name": "XMATCH",
    "syntax": "XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])",
    "category": "Lookup & Reference",
    "shortDescription": "Searches for a specified item in an array or range of cells, and then returns the item's relative position.",
    "longDescription": "XMATCH is the modern successor to MATCH. It defaults to an exact match, supports wildcard matches, approximate match selection, and searching top-to-bottom or bottom-to-top. It coordinates perfectly with INDEX.",
    "examples": [
      {
        "formula": "=XMATCH(\"Apple*\", A2:A10, 2)",
        "result": "1",
        "explanation": "Finds the relative index of the first item beginning with 'Apple' using a wildcard match (2)."
      }
    ],
    "keywords": [
      "position",
      "modern match",
      "xlookup match",
      "search position",
      "wildcard match"
    ],
    "link": "https://support.microsoft.com/en-us/office/xmatch-function-d966da31-7a6b-4a13-a1c6-5a33ed6a0312"
  },
  {
    "name": "CHOOSE",
    "syntax": "CHOOSE(index_num, value1, [value2], ...)",
    "category": "Lookup & Reference",
    "shortDescription": "Uses index_num to return a value from the list of value arguments.",
    "longDescription": "CHOOSE retrieves a value from a predefined list of up to 254 items based on a numerical index (e.g., 1 returns value1, 2 returns value2). Helpful for setting up scenarios or dynamic mappings.",
    "examples": [
      {
        "formula": "=CHOOSE(2, \"Low\", \"Medium\", \"High\")",
        "result": "Medium",
        "explanation": "Selects the 2nd value from the list."
      }
    ],
    "keywords": [
      "select",
      "choose value",
      "index list",
      "switch select",
      "option"
    ],
    "link": "https://support.microsoft.com/en-us/office/choose-function-fc5c184f-cb62-4ec7-a46e-38653b98f5bc"
  },
  {
    "name": "OFFSET",
    "syntax": "OFFSET(reference, rows, cols, [height], [width])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a reference to a range that is a specified number of rows and columns from a cell or range of cells.",
    "longDescription": "OFFSET starts at a reference cell and moves a set number of rows down and columns right, returning a reference to a new cell or a multi-cell block. It is useful for creating dynamic named ranges, although it is volatile and can slow down large sheets.",
    "examples": [
      {
        "formula": "=SUM(OFFSET(A1, 1, 0, 5, 1))",
        "result": "450",
        "explanation": "Starts at A1, offsets 1 row down (A2), and sums a range 5 rows high and 1 column wide (A2:A6)."
      }
    ],
    "keywords": [
      "move",
      "dynamic range",
      "shifting",
      "offset range",
      "row offset",
      "column offset"
    ],
    "link": "https://support.microsoft.com/en-us/office/offset-function-c8de19ae-dd79-4b9b-a14e-b4d906d11b66"
  },
  {
    "name": "INDIRECT",
    "syntax": "INDIRECT(ref_text, [a1])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the reference specified by a text string.",
    "longDescription": "INDIRECT converts a text string representing a cell reference (like 'A1' or 'B5') into an actual working reference. This allows you to dynamically build references inside formulas that don't change even when rows are deleted or inserted.",
    "examples": [
      {
        "formula": "=INDIRECT(\"B2\")",
        "result": "Value of B2",
        "explanation": "Evaluates the text string 'B2' as a reference and returns the contents of cell B2."
      },
      {
        "formula": "=SUM(INDIRECT(\"A1:A\" & B1))",
        "result": "150",
        "explanation": "If B1 contains 10, this evaluates to =SUM(A1:A10), dynamically adjusting the range based on the value in B1."
      }
    ],
    "keywords": [
      "dynamic reference",
      "text to cell",
      "indirect reference",
      "sheet name",
      "string reference"
    ],
    "link": "https://support.microsoft.com/en-us/office/indirect-function-474b3a3a-8a26-4f44-b491-92b6306fa261"
  },
  {
    "name": "ROW",
    "syntax": "ROW([reference])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the row number of a reference.",
    "longDescription": "ROW returns the index of a cell's row. If the argument is omitted, it returns the row number of the cell in which the formula is entered. Useful for creating sequential lists or tagging alternate row patterns.",
    "examples": [
      {
        "formula": "=ROW(C5)",
        "result": "5",
        "explanation": "Returns the row number of cell C5."
      }
    ],
    "keywords": [
      "row index",
      "row number",
      "current row",
      "vertical index"
    ],
    "link": "https://support.microsoft.com/en-us/office/row-function-3a63b74a-c4d0-4093-b49a-e76eb49a6d8d"
  },
  {
    "name": "COLUMN",
    "syntax": "COLUMN([reference])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the column number of a given cell reference.",
    "longDescription": "COLUMN returns the index of a cell's column (A=1, B=2, C=3, etc.). If the reference is omitted, it defaults to the column number containing the formula.",
    "examples": [
      {
        "formula": "=COLUMN(C5)",
        "result": "3",
        "explanation": "Returns 3 because column C is the 3rd column in the sheet."
      }
    ],
    "keywords": [
      "column index",
      "column number",
      "current column",
      "horizontal index"
    ],
    "link": "https://support.microsoft.com/en-us/office/column-function-44e8c754-711c-4df3-9da4-47a55042554b"
  },
  {
    "name": "ROWS",
    "syntax": "ROWS(array)",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the number of rows in a reference or array.",
    "longDescription": "ROWS counts the height of a reference range or array, returning the total row count.",
    "examples": [
      {
        "formula": "=ROWS(A2:C10)",
        "result": "9",
        "explanation": "Counts the number of rows between row 2 and row 10 inclusive."
      }
    ],
    "keywords": [
      "rows count",
      "range height",
      "array rows",
      "count rows"
    ],
    "link": "https://support.microsoft.com/en-us/office/rows-function-b592593e-3fc2-47f2-bec1-bda493811597"
  },
  {
    "name": "COLUMNS",
    "syntax": "COLUMNS(array)",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the number of columns in a reference or array.",
    "longDescription": "COLUMNS counts the width of a reference range or array, returning the total column count.",
    "examples": [
      {
        "formula": "=COLUMNS(A2:D10)",
        "result": "4",
        "explanation": "Counts the columns A, B, C, and D, returning 4."
      }
    ],
    "keywords": [
      "columns count",
      "range width",
      "array columns",
      "count columns"
    ],
    "link": "https://support.microsoft.com/en-us/office/columns-function-4e8e7b4e-e603-43e8-b177-956088fa48ca"
  },
  {
    "name": "TRANSPOSE",
    "syntax": "TRANSPOSE(array)",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a vertical range of cells as a horizontal range, or vice versa.",
    "longDescription": "TRANSPOSE flips the orientation of a range or array. Columns become rows, and rows become columns. In modern Excel, it automatically spills the transposed range.",
    "examples": [
      {
        "formula": "=TRANSPOSE(A1:B3)",
        "result": "Spilled Range",
        "explanation": "Converts a 3-row, 2-column table into a 2-row, 3-column table."
      }
    ],
    "keywords": [
      "rotate table",
      "columns to rows",
      "rows to columns",
      "flip array",
      "invert table"
    ],
    "link": "https://support.microsoft.com/en-us/office/transpose-function-ed039415-ed8a-4a81-93e9-4b6dfac76027"
  },
  {
    "name": "HYPERLINK",
    "syntax": "HYPERLINK(link_location, [friendly_name])",
    "category": "Lookup & Reference",
    "shortDescription": "Creates a shortcut or jump that opens a document stored on a network server, an intranet, or the Internet.",
    "longDescription": "HYPERLINK builds clickable links pointing to websites, email addresses, specific sheets, or bookmark locations in the file.",
    "examples": [
      {
        "formula": "=HYPERLINK(\"https://excelryt.com\", \"Visit excelryt\")",
        "result": "Clickable Link",
        "explanation": "Displays the text 'Visit excelryt' which when clicked opens the browser to that URL."
      }
    ],
    "keywords": [
      "url",
      "link",
      "anchor",
      "website link",
      "hyperlink click"
    ],
    "link": "https://support.microsoft.com/en-us/office/hyperlink-function-333c7ce6-c5ae-4164-9c47-7de9b76f577f"
  },
  {
    "name": "FORMULATEXT",
    "syntax": "FORMULATEXT(reference)",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a formula as a string.",
    "longDescription": "FORMULATEXT displays the underlying formula string of a referenced cell as plain text. Extremely helpful for tutorials, documentation, and auditing sheets.",
    "examples": [
      {
        "formula": "=FORMULATEXT(A1)",
        "result": "=SUM(B1:B10)",
        "explanation": "Reveals the exact formula string typed inside cell A1."
      }
    ],
    "keywords": [
      "formula to text",
      "show formula",
      "print syntax",
      "audit formula",
      "string formula"
    ],
    "link": "https://support.microsoft.com/en-us/office/formulatext-function-0a786771-54fd-4ae2-96ee-09cda35439c8"
  },
  {
    "name": "IF",
    "syntax": "IF(logical_test, value_if_true, [value_if_false])",
    "category": "Logical",
    "shortDescription": "Checks whether a condition is met, and returns one value if TRUE, and another value if FALSE.",
    "longDescription": "IF is the fundamental decision-making function in Excel. It evaluates a logical condition (e.g., A1 > 10) and branches. Multiple IF statements can be nested inside one another to handle multiple conditions.",
    "examples": [
      {
        "formula": "=IF(A2>=50, \"Pass\", \"Fail\")",
        "result": "Pass",
        "explanation": "If the score in A2 is 50 or higher, returns 'Pass'; otherwise, returns 'Fail'."
      }
    ],
    "keywords": [
      "condition",
      "conditional",
      "decision",
      "logic",
      "either or",
      "if statement",
      "test"
    ],
    "link": "https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2"
  },
  {
    "name": "AND",
    "syntax": "AND(logical1, [logical2], ...)",
    "category": "Logical",
    "shortDescription": "Returns TRUE if all of its arguments are TRUE; returns FALSE if one or more arguments are FALSE.",
    "longDescription": "AND evaluates multiple conditions and returns TRUE only if *every single* condition is met. It is frequently used inside IF statements to perform checks that require multiple criteria to be satisfied simultaneously.",
    "examples": [
      {
        "formula": "=AND(A2>10, B2<50)",
        "result": "TRUE",
        "explanation": "Returns TRUE if A2 is greater than 10 AND B2 is less than 50. If either is false, returns FALSE."
      }
    ],
    "keywords": [
      "both",
      "all",
      "intersection",
      "conjunction",
      "logic match",
      "multiple conditions"
    ],
    "link": "https://support.microsoft.com/en-us/office/and-function-5f19b2e8-e1df-4408-897a-ce285a19e9d9"
  },
  {
    "name": "OR",
    "syntax": "OR(logical1, [logical2], ...)",
    "category": "Logical",
    "shortDescription": "Returns TRUE if any argument is TRUE; returns FALSE if all arguments are FALSE.",
    "longDescription": "OR checks multiple conditions and returns TRUE if *at least one* is true. It only returns FALSE if every single input is false. Often nested inside IF formulas.",
    "examples": [
      {
        "formula": "=IF(OR(A2>90, B2>90), \"Bonus\", \"No Bonus\")",
        "result": "Bonus",
        "explanation": "Returns 'Bonus' if either A2 OR B2 is greater than 90."
      }
    ],
    "keywords": [
      "either",
      "any",
      "union",
      "disjunction",
      "logic match",
      "at least one"
    ],
    "link": "https://support.microsoft.com/en-us/office/or-function-7d17ad14-8700-4281-b308-00b131e22af0"
  },
  {
    "name": "NOT",
    "syntax": "NOT(logical)",
    "category": "Logical",
    "shortDescription": "Reverses the value of its argument.",
    "longDescription": "NOT changes TRUE to FALSE, and FALSE to TRUE. Useful for inverting checks.",
    "examples": [
      {
        "formula": "=NOT(A2=\"Active\")",
        "result": "FALSE",
        "explanation": "Returns TRUE if A2 is anything other than 'Active', and FALSE if it is exactly 'Active'."
      }
    ],
    "keywords": [
      "invert",
      "reverse",
      "opposite",
      "negate",
      "not equal"
    ],
    "link": "https://support.microsoft.com/en-us/office/not-function-9cfc6011-a054-40c7-a140-cd4ba2d87d77"
  },
  {
    "name": "XOR",
    "syntax": "XOR(logical1, [logical2], ...)",
    "category": "Logical",
    "shortDescription": "Returns a logical exclusive OR of all arguments.",
    "longDescription": "XOR returns TRUE if an odd number of arguments evaluate to TRUE, and FALSE otherwise. For two conditions, it returns TRUE only if *one* is true and the *other* is false.",
    "examples": [
      {
        "formula": "=XOR(TRUE, TRUE)",
        "result": "FALSE",
        "explanation": "Since both are true, XOR evaluates to FALSE (they are not exclusive)."
      }
    ],
    "keywords": [
      "exclusive or",
      "either but not both",
      "xor logic"
    ],
    "link": "https://support.microsoft.com/en-us/office/xor-function-1548d4c2-5e47-4f77-9a92-0533bba14f37"
  },
  {
    "name": "IFERROR",
    "syntax": "IFERROR(value, value_if_error)",
    "category": "Logical",
    "shortDescription": "Returns a value you specify if a formula evaluates to an error; otherwise, returns the result of the formula.",
    "longDescription": "IFERROR intercepts errors (such as #N/A, #VALUE!, #DIV/0!, #REF!) and substitutes them with a clean fallback value like 0, a blank cell, or a custom text message, preventing unsightly error codes from cluttering a spreadsheet.",
    "examples": [
      {
        "formula": "=IFERROR(A2/B2, 0)",
        "result": "0",
        "explanation": "If dividing A2 by B2 results in a division-by-zero or other error, returns 0 instead of the error code."
      }
    ],
    "keywords": [
      "error",
      "catch error",
      "fallback",
      "clean",
      "div/0",
      "n/a",
      "value error",
      "handle error"
    ],
    "link": "https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611"
  },
  {
    "name": "IFNA",
    "syntax": "IFNA(value, value_if_na)",
    "category": "Logical",
    "shortDescription": "Returns the value you specify if the expression resolves to #N/A; otherwise, returns the result of the expression.",
    "longDescription": "IFNA is a specialized version of IFERROR that *only* catches #N/A (Not Available) errors. This is useful for lookup functions, ensuring other structural formula errors (like #REF! or #VALUE!) still surface normally.",
    "examples": [
      {
        "formula": "=IFNA(VLOOKUP(100, A2:B5, 2, FALSE), \"Missing\")",
        "result": "Missing",
        "explanation": "If the lookup fails to find ID 100 (#N/A), returns 'Missing'. If it fails due to a broken reference (#REF!), the #REF! error is preserved."
      }
    ],
    "keywords": [
      "na error",
      "n/a catch",
      "lookup fallback",
      "not found"
    ],
    "link": "https://support.microsoft.com/en-us/office/ifna-function-6626c961-a569-42fc-a49d-79b4951fd461"
  },
  {
    "name": "IFS",
    "syntax": "IFS(logical_test1, value_if_true1, [logical_test2, value_if_true2], ...)",
    "category": "Logical",
    "shortDescription": "Checks whether one or more conditions are met and returns a value that corresponds to the first TRUE condition.",
    "longDescription": "IFS evaluates multiple conditions sequentially without requiring deeply nested IF statements. It returns the value associated with the first condition that evaluates to TRUE.",
    "examples": [
      {
        "formula": "=IFS(A2>=90, \"A\", A2>=80, \"B\", A2>=70, \"C\", TRUE, \"F\")",
        "result": "B",
        "explanation": "Checks score A2. If >= 90, grade is A; else if >= 80, grade is B; else if >= 70, grade is C; otherwise (using TRUE as a catch-all), grade is F."
      }
    ],
    "keywords": [
      "multiple IF",
      "nested IF alternative",
      "conditions",
      "grades",
      "switch",
      "logic branch"
    ],
    "link": "https://support.microsoft.com/en-us/office/ifs-function-36329a26-37b2-467c-972b-4a39bd951d45"
  },
  {
    "name": "SWITCH",
    "syntax": "SWITCH(expression, value1, result1, [value2, result2], ..., [default])",
    "category": "Logical",
    "shortDescription": "Evaluates an expression against a list of values and returns the result corresponding to the first matching value. If there is no match, an optional default value may be returned.",
    "longDescription": "SWITCH evaluates a single target value or expression, then searches a list of exact-match pairs for a corresponding result. It is much cleaner than nested IFs when you are checking a single column for exact values (like codes, days of the week, or IDs).",
    "examples": [
      {
        "formula": "=SWITCH(A2, 1, \"Active\", 2, \"Pending\", 3, \"Closed\", \"Unknown\")",
        "result": "Pending",
        "explanation": "Evaluates the code in A2. If it is 1, returns 'Active'; if 2, returns 'Pending'; if 3, returns 'Closed'; otherwise, returns 'Unknown'."
      }
    ],
    "keywords": [
      "evaluate",
      "match value",
      "if-else alternative",
      "case switch",
      "decode",
      "mapping"
    ],
    "link": "https://support.microsoft.com/en-us/office/switch-function-47ab33c0-28ce-4530-8a45-d532ec4aa25e"
  },
  {
    "name": "TRUE",
    "syntax": "TRUE()",
    "category": "Logical",
    "shortDescription": "Returns the logical value TRUE.",
    "longDescription": "TRUE returns the boolean value TRUE. Usually entered directly in formulas without parentheses as a shorthand.",
    "examples": [
      {
        "formula": "=IF(A1=1, TRUE(), FALSE())",
        "result": "TRUE",
        "explanation": "Returns the logical boolean TRUE if cell A1 equals 1."
      }
    ],
    "keywords": [
      "boolean true",
      "true value",
      "logic true"
    ],
    "link": "https://support.microsoft.com/en-us/office/true-function-7652c6e3-8987-48d0-97cd-ef223246b3fb"
  },
  {
    "name": "FALSE",
    "syntax": "FALSE()",
    "category": "Logical",
    "shortDescription": "Returns the logical value FALSE.",
    "longDescription": "FALSE returns the boolean value FALSE.",
    "examples": [
      {
        "formula": "=IF(A1=1, TRUE(), FALSE())",
        "result": "FALSE",
        "explanation": "Returns the logical boolean FALSE if cell A1 does not equal 1."
      }
    ],
    "keywords": [
      "boolean false",
      "false value",
      "logic false"
    ],
    "link": "https://support.microsoft.com/en-us/office/false-function-2d58dfa5-9c03-4259-bf8f-f0ae14346904"
  },
  {
    "name": "CONCAT",
    "syntax": "CONCAT(text1, [text2], ...)",
    "category": "Text",
    "shortDescription": "Combines the text from multiple ranges and/or strings, but does not provide delimiter or ignore_empty arguments.",
    "longDescription": "CONCAT is the updated version of CONCATENATE. Unlike the old function, it supports full range references (e.g. A1:C10) to merge all cells in that block into a single text block, without needing a separator.",
    "examples": [
      {
        "formula": "=CONCAT(\"User: \", A2)",
        "result": "User: Rajat",
        "explanation": "Joins the static label with the value in cell A2."
      }
    ],
    "keywords": [
      "concatenate",
      "join",
      "combine",
      "string link",
      "merge text"
    ],
    "link": "https://support.microsoft.com/en-us/office/concat-function-9b1a9a3f-94ff-41af-9736-694cbd6b4ca2"
  },
  {
    "name": "TEXTJOIN",
    "syntax": "TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)",
    "category": "Text",
    "shortDescription": "Combines text from multiple ranges and/or strings, and includes a delimiter you specify between each text value.",
    "longDescription": "TEXTJOIN is the modern and powerful way to concatenate text. It automatically inserts a delimiter (like a comma, space, or hyphen) between items and includes a flag to skip empty cells, making list compilation extremely easy.",
    "examples": [
      {
        "formula": "=TEXTJOIN(\", \", TRUE, A2:A4)",
        "result": "Red, Blue, Green",
        "explanation": "Combines the values in cells A2, A3, and A4 with a comma and a space, ignoring any empty cells in that range."
      }
    ],
    "keywords": [
      "concatenate",
      "join text",
      "combine strings",
      "merge cells",
      "separator",
      "delimiter",
      "implode"
    ],
    "link": "https://support.microsoft.com/en-us/office/textjoin-function-357b449a-ec91-49d0-80c3-0e8fc845691c"
  },
  {
    "name": "LEFT",
    "syntax": "LEFT(text, [num_chars])",
    "category": "Text",
    "shortDescription": "Returns the first character or characters in a text string, based on the number of characters you specify.",
    "longDescription": "LEFT extracts a specified number of characters starting from the very beginning (left-hand side) of a text string. Highly useful for splitting codes, prefixes, or area codes.",
    "examples": [
      {
        "formula": "=LEFT(\"EXCELRYT-2026\", 8)",
        "result": "EXCELRYT",
        "explanation": "Extracts the first 8 characters from the left of the string."
      }
    ],
    "keywords": [
      "extract text",
      "start of string",
      "substring",
      "prefix",
      "left side",
      "chop text"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20LEFT%20function"
  },
  {
    "name": "RIGHT",
    "syntax": "RIGHT(text, [num_chars])",
    "category": "Text",
    "shortDescription": "Returns the last character or characters in a text string, based on the number of characters you specify.",
    "longDescription": "RIGHT extracts a specified number of characters starting from the end (right-hand side) of a text string. Useful for retrieving suffixes, years from codes, or trailing IDs.",
    "examples": [
      {
        "formula": "=RIGHT(\"EXCELRYT-2026\", 4)",
        "result": "2026",
        "explanation": "Extracts the last 4 characters from the right of the string."
      }
    ],
    "keywords": [
      "extract text",
      "end of string",
      "suffix",
      "right side",
      "substring"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20RIGHT%20function"
  },
  {
    "name": "MID",
    "syntax": "MID(text, start_num, num_chars)",
    "category": "Text",
    "shortDescription": "Returns a specific number of characters from a text string, starting at the position you specify, based on the number of characters you specify.",
    "longDescription": "MID extracts characters from the middle of a string. You define the starting position (1-indexed) and how many characters to copy. Commonly combined with FIND or SEARCH to extract dynamic sub-portions.",
    "examples": [
      {
        "formula": "=MID(\"ID-99238-US\", 4, 5)",
        "result": "99238",
        "explanation": "Starts at the 4th character ('9') and extracts 5 characters."
      }
    ],
    "keywords": [
      "substring",
      "middle of text",
      "extract characters",
      "parse",
      "slice text"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20MID%20function"
  },
  {
    "name": "LEN",
    "syntax": "LEN(text)",
    "category": "Text",
    "shortDescription": "Returns the number of characters in a text string.",
    "longDescription": "LEN counts the total number of characters in a string, including letters, numbers, spaces, and punctuation. Essential for validations and calculating offsets for text slicing.",
    "examples": [
      {
        "formula": "=LEN(\"excelryt.com\")",
        "result": "13",
        "explanation": "Returns the count of all characters in 'excelryt.com'."
      }
    ],
    "keywords": [
      "count characters",
      "length of text",
      "string length",
      "size"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20LEN%20function"
  },
  {
    "name": "FIND",
    "syntax": "FIND(find_text, within_text, [start_num])",
    "category": "Text",
    "shortDescription": "Locates one text string within another text string, and returns the starting position of the find_text. Case-sensitive.",
    "longDescription": "FIND returns the position number of a character or substring within a text string. It is case-sensitive and does not support wildcards. If the text isn't found, it returns a #VALUE! error.",
    "examples": [
      {
        "formula": "=FIND(\"R\", \"excelRyt\")",
        "result": "6",
        "explanation": "Finds the uppercase letter 'R' inside 'excelRyt' and returns its position (6th character)."
      }
    ],
    "keywords": [
      "locate character",
      "case-sensitive search",
      "position of text",
      "text index"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20FIND%20function"
  },
  {
    "name": "SEARCH",
    "syntax": "SEARCH(find_text, within_text, [start_num])",
    "category": "Text",
    "shortDescription": "Locates one text string within another text string, and returns the starting position. Case-insensitive and supports wildcards.",
    "longDescription": "SEARCH behaves like FIND but is case-insensitive. It also supports wildcards like `?` (any single character) and `*` (any sequence of characters), making it highly useful for partial-match search logic.",
    "examples": [
      {
        "formula": "=SEARCH(\"ryt\", \"EXCELRYT\")",
        "result": "6",
        "explanation": "Performs a case-insensitive search for 'ryt' in 'EXCELRYT' and returns its starting position (6)."
      }
    ],
    "keywords": [
      "locate character",
      "case-insensitive search",
      "find index",
      "wildcard search",
      "contains text"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20SEARCH%20function"
  },
  {
    "name": "SUBSTITUTE",
    "syntax": "SUBSTITUTE(text, old_text, new_text, [instance_num])",
    "category": "Text",
    "shortDescription": "Substitutes new_text for old_text in a text string.",
    "longDescription": "SUBSTITUTE replaces occurrences of a specific character or substring within a text block with a new string. It is case-sensitive and allows you to specify *which* occurrence to replace (or replace all if omitted).",
    "examples": [
      {
        "formula": "=SUBSTITUTE(\"2026-06-08\", \"-\", \"/\")",
        "result": "2026/06/08",
        "explanation": "Replaces all hyphens with forward slashes."
      },
      {
        "formula": "=SUBSTITUTE(\"apple apple\", \"apple\", \"orange\", 2)",
        "result": "apple orange",
        "explanation": "Replaces only the 2nd occurrence of the word 'apple'."
      }
    ],
    "keywords": [
      "replace text",
      "swap characters",
      "substitute string",
      "change letters",
      "case-sensitive replace"
    ],
    "link": "https://support.microsoft.com/en-us/office/substitute-function-6434944e-a904-4336-a9b0-1e58df3bc332"
  },
  {
    "name": "REPLACE",
    "syntax": "REPLACE(old_text, start_num, num_chars, new_text)",
    "category": "Text",
    "shortDescription": "Replaces part of a text string, based on the number of characters you specify, with a different text string.",
    "longDescription": "REPLACE modifies a string by cutting out a portion at a specific start index and replacing it with a new string, regardless of what characters were originally there.",
    "examples": [
      {
        "formula": "=REPLACE(\"ID-2026-US\", 4, 4, \"9999\")",
        "result": "ID-9999-US",
        "explanation": "Replaces the 4 characters starting at position 4 ('2026') with '9999'."
      }
    ],
    "keywords": [
      "replace index",
      "overwrite text",
      "modify substring",
      "insert text"
    ],
    "link": "https://support.microsoft.com/en-us/search?query=excel%20REPLACE%20function"
  },
  {
    "name": "UPPER",
    "syntax": "UPPER(text)",
    "category": "Text",
    "shortDescription": "Converts text to uppercase.",
    "longDescription": "UPPER converts all lowercase letters in a text string to uppercase.",
    "examples": [
      {
        "formula": "=UPPER(\"excelryt\")",
        "result": "EXCELRYT",
        "explanation": "Capitalizes all letters."
      }
    ],
    "keywords": [
      "uppercase",
      "capitalize",
      "big letters",
      "all caps"
    ],
    "link": "https://support.microsoft.com/en-us/office/upper-function-c11f29b3-d1a3-4537-8df6-04d0049963d6"
  },
  {
    "name": "LOWER",
    "syntax": "LOWER(text)",
    "category": "Text",
    "shortDescription": "Converts all uppercase letters in a text string to lowercase.",
    "longDescription": "LOWER converts all capital letters in a string to lowercase. Useful for casing normalization.",
    "examples": [
      {
        "formula": "=LOWER(\"EXCELRYT\")",
        "result": "excelryt",
        "explanation": "Converts all letters to lowercase."
      }
    ],
    "keywords": [
      "lowercase",
      "small letters",
      "normalize case"
    ],
    "link": "https://support.microsoft.com/en-us/office/lower-function-3f21df02-a80c-44b2-afaf-81358f9fdeb4"
  },
  {
    "name": "PROPER",
    "syntax": "PROPER(text)",
    "category": "Text",
    "shortDescription": "Capitalizes the first letter in each word of a text value.",
    "longDescription": "PROPER converts the first letter of each word to uppercase and all remaining letters in the word to lowercase, formatting text in Title Case (e.g. for naming layouts).",
    "examples": [
      {
        "formula": "=PROPER(\"rajat gupta\")",
        "result": "Rajat Gupta",
        "explanation": "Capitalizes the first letter of both 'rajat' and 'gupta'."
      }
    ],
    "keywords": [
      "titlecase",
      "capitalize names",
      "title case",
      "clean names"
    ],
    "link": "https://support.microsoft.com/en-us/office/proper-function-52a5a283-e8b2-49be-8506-b2887b889f94"
  },
  {
    "name": "TRIM",
    "syntax": "TRIM(text)",
    "category": "Text",
    "shortDescription": "Removes all spaces from text except for single spaces between words.",
    "longDescription": "TRIM cleans up text by stripping out leading spaces, trailing spaces, and collapsing multiple consecutive interior spaces into a single space. Extremely helpful when sanitizing user input or web-scraped data.",
    "examples": [
      {
        "formula": "=TRIM(\"  Clean   Spaces  \")",
        "result": "Clean Spaces",
        "explanation": "Removes the leading spaces, trailing spaces, and reduces the middle space gap to a single space."
      }
    ],
    "keywords": [
      "remove spaces",
      "clean text",
      "strip whitespace",
      "sanitize",
      "double spaces"
    ],
    "link": "https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9"
  },
  {
    "name": "CLEAN",
    "syntax": "CLEAN(text)",
    "category": "Text",
    "shortDescription": "Removes all nonprintable characters from text.",
    "longDescription": "CLEAN strips out non-printable ASCII codes (0 to 31) from text strings. Often paired with TRIM to wash imported data from external systems or databases.",
    "examples": [
      {
        "formula": "=CLEAN(CHAR(7) & \"Clean Data\" & CHAR(10))",
        "result": "Clean Data",
        "explanation": "Removes non-printable ASCII characters like beep (7) and line break (10)."
      }
    ],
    "keywords": [
      "nonprintable",
      "strip characters",
      "sanitize import",
      "remove ascii"
    ],
    "link": "https://support.microsoft.com/en-us/office/clean-function-26f3d7c5-475f-4a9c-90e5-4b8ba987ba41"
  },
  {
    "name": "TEXT",
    "syntax": "TEXT(value, format_text)",
    "category": "Text",
    "shortDescription": "Converts a value to text in a specific number format.",
    "longDescription": "TEXT formats a numeric or date value using custom formatting codes (like 'yyyy-mm-dd' or '$#,##0.00') and returns it as a text string. Crucial for embedding formatted dates or currencies directly inside text sentences.",
    "examples": [
      {
        "formula": "=TEXT(TODAY(), \"yyyy-mm-dd\")",
        "result": "2026-06-08",
        "explanation": "Formats today's date code as a readable text date in year-month-day order."
      },
      {
        "formula": "=\"Total: \" & TEXT(1500.5, \"$#,##0.00\")",
        "result": "Total: $1,500.50",
        "explanation": "Formats the raw number into a neat dollar format before appending it to text."
      }
    ],
    "keywords": [
      "format number",
      "format date",
      "convert to string",
      "currency text",
      "number format"
    ],
    "link": "https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c"
  },
  {
    "name": "VALUE",
    "syntax": "VALUE(text)",
    "category": "Text",
    "shortDescription": "Converts a text string that represents a number to a number.",
    "longDescription": "VALUE changes a string-based number (like \"$125.00\" or \"50\") into a raw, calculable number value. Excel usually handles this automatically, but VALUE forces it.",
    "examples": [
      {
        "formula": "=VALUE(\"125.50\") * 2",
        "result": "251",
        "explanation": "Converts the string '125.50' to the number 125.5 and multiplies by 2."
      }
    ],
    "keywords": [
      "text to number",
      "convert float",
      "string value",
      "parse integer"
    ],
    "link": "https://support.microsoft.com/en-us/office/value-function-257d0108-07dc-437d-ae1c-bc2d3953d8c2"
  },
  {
    "name": "EXACT",
    "syntax": "EXACT(text1, text2)",
    "category": "Text",
    "shortDescription": "Checks whether two text strings are exactly equal, and returns TRUE or FALSE. Case-sensitive.",
    "longDescription": "EXACT compares two strings. Unlike standard equality (=), EXACT is strictly case-sensitive, making it useful for verifying passwords, usernames, or key codes.",
    "examples": [
      {
        "formula": "=EXACT(\"excel\", \"EXCEL\")",
        "result": "FALSE",
        "explanation": "Returns FALSE because the cases do not match."
      }
    ],
    "keywords": [
      "case sensitive equality",
      "strict equal",
      "match case",
      "compare string"
    ],
    "link": "https://support.microsoft.com/en-us/office/exact-function-d3087698-fc15-4a15-9631-12575cf29926"
  },
  {
    "name": "REPT",
    "syntax": "REPT(text, number_times)",
    "category": "Text",
    "shortDescription": "Repeats text a given number of times.",
    "longDescription": "REPT duplicates a string a set number of times. Used for building low-key text charts or adding padding spaces.",
    "examples": [
      {
        "formula": "=REPT(\"*\", 5)",
        "result": "*****",
        "explanation": "Repeats the asterisk character five times."
      }
    ],
    "keywords": [
      "repeat character",
      "duplicate text",
      "padding text",
      "bar chart shorthand"
    ],
    "link": "https://support.microsoft.com/en-us/office/rept-function-04c4d778-e712-43b4-9c15-d656582bb061"
  },
  {
    "name": "CHAR",
    "syntax": "CHAR(number)",
    "category": "Text",
    "shortDescription": "Returns the character specified by a number.",
    "longDescription": "CHAR retrieves the character matching the provided ASCII decimal code (1 to 255). A key use case is introducing line breaks (`CHAR(10)` on Windows/macOS) into strings.",
    "examples": [
      {
        "formula": "=\"Line 1\" & CHAR(10) & \"Line 2\"",
        "result": "Line 1 [newline] Line 2",
        "explanation": "Inserts a line break between the two text strings."
      }
    ],
    "keywords": [
      "ascii code",
      "ascii character",
      "line break code",
      "special character"
    ],
    "link": "https://support.microsoft.com/en-us/office/char-function-bbd249c8-b36e-4a91-8017-1c133f9b837a"
  },
  {
    "name": "CODE",
    "syntax": "CODE(text)",
    "category": "Text",
    "shortDescription": "Returns a numeric code for the first character in a text string.",
    "longDescription": "CODE returns the ASCII decimal code of the first character in a string. Opposite of CHAR.",
    "examples": [
      {
        "formula": "=CODE(\"A\")",
        "result": "65",
        "explanation": "Returns the ASCII code of the capital letter A."
      }
    ],
    "keywords": [
      "char code",
      "ascii decimal",
      "get code"
    ],
    "link": "https://support.microsoft.com/en-us/office/code-function-c32b692b-2ed0-4a04-bdd9-75640144b928"
  },
  {
    "name": "SUM",
    "syntax": "SUM(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Adds all the numbers in a range of cells.",
    "longDescription": "SUM is the most basic math function. It adds up individual values, cell references, or entire multi-column/multi-row ranges.",
    "examples": [
      {
        "formula": "=SUM(A2:A10)",
        "result": "1500",
        "explanation": "Adds all numbers in cells A2 through A10."
      }
    ],
    "keywords": [
      "add",
      "total",
      "plus",
      "summation",
      "calculate total"
    ],
    "link": "https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89"
  },
  {
    "name": "SUMIF",
    "syntax": "SUMIF(range, criteria, [sum_range])",
    "category": "Math & Trig",
    "shortDescription": "Adds the cells specified by a given criteria.",
    "longDescription": "SUMIF adds numbers in a range based on a single condition. If the range to evaluate is different from the range containing the values to sum, you pass a third `sum_range` argument.",
    "examples": [
      {
        "formula": "=SUMIF(A2:A10, \">100\")",
        "result": "850",
        "explanation": "Sums all values in A2:A10 that are strictly greater than 100."
      },
      {
        "formula": "=SUMIF(A2:A10, \"Fruit\", B2:B10)",
        "result": "$34.50",
        "explanation": "Checks cells A2:A10 for 'Fruit'. If found, sums the corresponding price in column B."
      }
    ],
    "keywords": [
      "conditional sum",
      "add if",
      "sum criteria",
      "conditional math"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b"
  },
  {
    "name": "SUMIFS",
    "syntax": "SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Adds the cells in a range that meet multiple criteria.",
    "longDescription": "SUMIFS is the multi-condition counterpart to SUMIF. Note that the parameters are rearranged: the `sum_range` is now the *first* argument, followed by pairs of criteria ranges and criteria. Up to 127 criteria pairs can be added.",
    "examples": [
      {
        "formula": "=SUMIFS(C2:C10, A2:A10, \"Fruit\", B2:B10, \"Red\")",
        "result": "$18.00",
        "explanation": "Sums values in sales column C only if category in A is 'Fruit' AND color in B is 'Red'."
      }
    ],
    "keywords": [
      "multiple criteria sum",
      "sum if and",
      "complex sum",
      "advanced math"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b"
  },
  {
    "name": "SUMPRODUCT",
    "syntax": "SUMPRODUCT(array1, [array2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Multiplies corresponding components in the given arrays, and returns the sum of those products.",
    "longDescription": "SUMPRODUCT multiplies matching items in one or more arrays together, then sums the results. This is highly useful for calculating weighted averages, total invoice values (quantity * rate), or executing advanced conditional sum logic without helpers.",
    "examples": [
      {
        "formula": "=SUMPRODUCT(A2:A5, B2:B5)",
        "result": "190",
        "explanation": "Multiplies A2*B2, A3*B3, A4*B4, A5*B5, and then sums the products: (2*10) + (3*20) + (1*30) + (4*20) = 20+60+30+80 = 190."
      }
    ],
    "keywords": [
      "multiply arrays",
      "weighted average",
      "product sum",
      "matrix math",
      "array operation"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e"
  },
  {
    "name": "PRODUCT",
    "syntax": "PRODUCT(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Multiplies all the numbers given as arguments.",
    "longDescription": "PRODUCT multiplies a list of numbers or a range together. Suffixes the job of using several asterisk multiplication indicators.",
    "examples": [
      {
        "formula": "=PRODUCT(2, 3, 4)",
        "result": "24",
        "explanation": "Calculates 2 * 3 * 4."
      }
    ],
    "keywords": [
      "multiply",
      "multiply range",
      "factors multiplication"
    ],
    "link": "https://support.microsoft.com/en-us/office/product-function-8e6b5b24-90ee-4650-aeec-80982a0512ce"
  },
  {
    "name": "ROUND",
    "syntax": "ROUND(number, num_digits)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number to a specified number of digits.",
    "longDescription": "ROUND adjusts a value to a set number of decimal places according to standard mathematical rounding rules (0-4 round down, 5-9 round up). Negative values for `num_digits` round to the left of the decimal (tens, hundreds).",
    "examples": [
      {
        "formula": "=ROUND(125.867, 2)",
        "result": "125.87",
        "explanation": "Rounds to two decimal places."
      },
      {
        "formula": "=ROUND(125.867, -2)",
        "result": "100",
        "explanation": "Rounds to the nearest hundred."
      }
    ],
    "keywords": [
      "decimal",
      "round number",
      "adjust decimals",
      "math round",
      "nearest decimal"
    ],
    "link": "https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c"
  },
  {
    "name": "ROUNDUP",
    "syntax": "ROUNDUP(number, num_digits)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number up, away from 0.",
    "longDescription": "ROUNDUP behaves like ROUND but forces the number to always round upwards, regardless of the digit value.",
    "examples": [
      {
        "formula": "=ROUNDUP(3.141, 1)",
        "result": "3.2",
        "explanation": "Rounds up to one decimal place."
      }
    ],
    "keywords": [
      "ceiling",
      "force round up",
      "round up decimal"
    ],
    "link": "https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7"
  },
  {
    "name": "ROUNDDOWN",
    "syntax": "ROUNDDOWN(number, num_digits)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number down, toward 0.",
    "longDescription": "ROUNDDOWN forces a number to round down (truncate) toward zero.",
    "examples": [
      {
        "formula": "=ROUNDDOWN(3.149, 2)",
        "result": "3.14",
        "explanation": "Rounds down (chops off) at two decimal places."
      }
    ],
    "keywords": [
      "floor",
      "force round down",
      "truncate decimal"
    ],
    "link": "https://support.microsoft.com/en-us/office/rounddown-function-2ec94c73-241f-4b01-8c6f-17e6d7968f53"
  },
  {
    "name": "MROUND",
    "syntax": "MROUND(number, multiple)",
    "category": "Math & Trig",
    "shortDescription": "Returns a number rounded to the desired multiple.",
    "longDescription": "MROUND rounds a number to the nearest specified multiple (like nearest 5, 0.25, or 10). If the remainder of division is equal to or greater than half the multiple, it rounds up.",
    "examples": [
      {
        "formula": "=MROUND(12, 5)",
        "result": "10",
        "explanation": "Rounds 12 to the nearest multiple of 5 (10 is closer than 15)."
      }
    ],
    "keywords": [
      "round multiple",
      "nearest five",
      "nickel rounding",
      "round time"
    ],
    "link": "https://support.microsoft.com/en-us/office/mround-function-c299c3b0-15a5-426d-aa4b-d2d5b3baf427"
  },
  {
    "name": "INT",
    "syntax": "INT(number)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number down to the nearest integer.",
    "longDescription": "INT strips off the decimal portion of a number and returns the integer portion. For negative numbers, it rounds down away from zero (e.g. -4.2 becomes -5).",
    "examples": [
      {
        "formula": "=INT(8.9)",
        "result": "8",
        "explanation": "Returns the integer portion, rounding down."
      }
    ],
    "keywords": [
      "integer",
      "chop decimals",
      "whole number",
      "round down int"
    ],
    "link": "https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef"
  },
  {
    "name": "ABS",
    "syntax": "ABS(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the absolute value of a number.",
    "longDescription": "ABS strips the sign from a number, converting negative numbers into positive numbers and leaving positive numbers unchanged.",
    "examples": [
      {
        "formula": "=ABS(-12.5)",
        "result": "12.5",
        "explanation": "Returns the absolute value without the negative sign."
      }
    ],
    "keywords": [
      "absolute value",
      "positive only",
      "strip sign",
      "unsigned number"
    ],
    "link": "https://support.microsoft.com/en-us/office/abs-function-3420200f-5628-4e8c-99da-c99d7c87713c"
  },
  {
    "name": "MOD",
    "syntax": "MOD(number, divisor)",
    "category": "Math & Trig",
    "shortDescription": "Returns the remainder after number is divided by divisor.",
    "longDescription": "MOD calculates the modulo (remainder) after dividing one number by another. Extremely useful for identifying alternate row patterns (even/odd) or extracting fractional time components.",
    "examples": [
      {
        "formula": "=MOD(10, 3)",
        "result": "1",
        "explanation": "10 divided by 3 has a remainder of 1."
      },
      {
        "formula": "=IF(MOD(ROW(), 2)=0, \"Even Row\", \"Odd Row\")",
        "result": "Even Row",
        "explanation": "Checks if the current row number is divisible by 2 to tag alternate rows."
      }
    ],
    "keywords": [
      "remainder",
      "division remainder",
      "modulo",
      "even odd row",
      "patterns"
    ],
    "link": "https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3"
  },
  {
    "name": "CEILING",
    "syntax": "CEILING(number, significance)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number up, to the nearest integer or to the nearest multiple of significance.",
    "longDescription": "CEILING rounds a number up away from zero to the nearest specified multiple. Very useful for currency rounding or packaging units.",
    "examples": [
      {
        "formula": "=CEILING(4.1, 1)",
        "result": "5",
        "explanation": "Rounds 4.1 up to the nearest integer (5)."
      }
    ],
    "keywords": [
      "ceiling match",
      "round up multiple",
      "grid alignment"
    ],
    "link": "https://support.microsoft.com/en-us/office/ceiling-function-0a5cd7c8-0720-4f0a-bd2c-c943e510899f"
  },
  {
    "name": "FLOOR",
    "syntax": "FLOOR(number, significance)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number down, toward zero, to the nearest multiple of significance.",
    "longDescription": "FLOOR rounds a number down toward zero to the nearest specified multiple. Useful for batching and binning calculations.",
    "examples": [
      {
        "formula": "=FLOOR(4.8, 1)",
        "result": "4",
        "explanation": "Rounds 4.8 down to the nearest integer."
      }
    ],
    "keywords": [
      "floor match",
      "round down multiple",
      "binning"
    ],
    "link": "https://support.microsoft.com/en-us/office/floor-function-14bb497c-24f2-4e04-b327-b0b4de5a8886"
  },
  {
    "name": "POWER",
    "syntax": "POWER(number, power)",
    "category": "Math & Trig",
    "shortDescription": "Returns the result of a number raised to a power.",
    "longDescription": "POWER raises a base number to an exponent (e.g. base^exponent). Serves as a function alternative to the caret (`^`) operator.",
    "examples": [
      {
        "formula": "=POWER(5, 2)",
        "result": "25",
        "explanation": "Calculates 5 squared."
      }
    ],
    "keywords": [
      "exponent",
      "squared",
      "cubed",
      "raise power",
      "math power"
    ],
    "link": "https://support.microsoft.com/en-us/office/power-function-d3f2908b-56f4-4c3f-895a-07fb519c362a"
  },
  {
    "name": "SQRT",
    "syntax": "SQRT(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns a positive square root.",
    "longDescription": "SQRT calculates the square root of a positive number. Passing a negative number throws a #NUM! error.",
    "examples": [
      {
        "formula": "=SQRT(81)",
        "result": "9",
        "explanation": "Returns the square root of 81."
      }
    ],
    "keywords": [
      "square root",
      "radical",
      "sqrt power"
    ],
    "link": "https://support.microsoft.com/en-us/office/sqrt-function-654975c2-05c4-4831-9a24-2c65e4040fdf"
  },
  {
    "name": "PI",
    "syntax": "PI()",
    "category": "Math & Trig",
    "shortDescription": "Returns the mathematical constant pi, 3.14159265358979, accurate to 15 digits.",
    "longDescription": "PI returns the value of Pi. Frequently used in trigonometry and calculating circle areas or sphere volumes.",
    "examples": [
      {
        "formula": "=PI() * 10",
        "result": "31.4159...",
        "explanation": "Multiplies Pi by 10."
      }
    ],
    "keywords": [
      "pi constant",
      "circle geometry",
      "trig math"
    ],
    "link": "https://support.microsoft.com/en-us/office/pi-function-264199d0-a3ba-46b8-975a-c4a04608989b"
  },
  {
    "name": "RAND",
    "syntax": "RAND()",
    "category": "Math & Trig",
    "shortDescription": "Returns an evenly distributed random real number greater than or equal to 0 and less than 1.",
    "longDescription": "RAND returns a fractional random decimal between 0 and 1. It is a volatile function that regenerates a new value upon every worksheet calculation.",
    "examples": [
      {
        "formula": "=RAND()",
        "result": "0.4829...",
        "explanation": "Generates a random decimal."
      }
    ],
    "keywords": [
      "random decimal",
      "randomize",
      "probability",
      "sample generator"
    ],
    "link": "https://support.microsoft.com/en-us/office/rand-function-4cbfa695-8869-4788-8d90-021ea9f5be73"
  },
  {
    "name": "RANDBETWEEN",
    "syntax": "RANDBETWEEN(bottom, top)",
    "category": "Math & Trig",
    "shortDescription": "Returns a random integer number between the numbers you specify.",
    "longDescription": "RANDBETWEEN generates a random whole number between the defined minimum and maximum limits. Volatile.",
    "examples": [
      {
        "formula": "=RANDBETWEEN(1, 100)",
        "result": "42",
        "explanation": "Generates a random whole number between 1 and 100."
      }
    ],
    "keywords": [
      "random integer",
      "dice roll",
      "random number",
      "sample picker"
    ],
    "link": "https://support.microsoft.com/en-us/office/randbetween-function-4cc7f0d1-87dc-4eb7-987f-a469ab381685"
  },
  {
    "name": "SUBTOTAL",
    "syntax": "SUBTOTAL(function_num, ref1, [ref2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns a subtotal in a list or database.",
    "longDescription": "SUBTOTAL calculates aggregated values (like SUM, AVERAGE, COUNT, MAX) for a filtered table range, automatically ignoring rows that have been hidden by a filter. The function number determines the math operation.",
    "examples": [
      {
        "formula": "=SUBTOTAL(9, A2:A100)",
        "result": "$14,200",
        "explanation": "Sums range A2:A100, but only adds cells that are currently visible in a filtered list. 9 specifies SUM."
      }
    ],
    "keywords": [
      "filtered sum",
      "ignore hidden rows",
      "subtotal table",
      "list math"
    ],
    "link": "https://support.microsoft.com/en-us/office/subtotal-function-7b027003-f060-4ade-9040-e478765b9939"
  },
  {
    "name": "AVERAGE",
    "syntax": "AVERAGE(number1, [number2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the average (arithmetic mean) of its arguments.",
    "longDescription": "AVERAGE calculates the arithmetic mean by summing the numbers in a range and dividing by the count of numeric entries. It ignores text cells and blanks.",
    "examples": [
      {
        "formula": "=AVERAGE(A2:A10)",
        "result": "78.5",
        "explanation": "Calculates the average value of the numbers in A2:A10."
      }
    ],
    "keywords": [
      "mean",
      "average value",
      "arithmetic mean",
      "middle value"
    ],
    "link": "https://support.microsoft.com/en-us/office/average-function-047bac88-d466-426c-a32b-8f33eb960cf6"
  },
  {
    "name": "AVERAGEIF",
    "syntax": "AVERAGEIF(range, criteria, [average_range])",
    "category": "Statistical",
    "shortDescription": "Returns the average (arithmetic mean) of all the cells in a range that meet a given criteria.",
    "longDescription": "AVERAGEIF calculates the mean for cells in a range matching a single condition.",
    "examples": [
      {
        "formula": "=AVERAGEIF(B2:B10, \">100\")",
        "result": "250",
        "explanation": "Averages all values in range B2:B10 that are greater than 100."
      }
    ],
    "keywords": [
      "conditional average",
      "mean if",
      "average matches"
    ],
    "link": "https://support.microsoft.com/en-us/office/averageif-function-faec8e2e-0dec-4308-af69-f5576d8ac642"
  },
  {
    "name": "AVERAGEIFS",
    "syntax": "AVERAGEIFS(average_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the average (arithmetic mean) of all cells that meet multiple criteria.",
    "longDescription": "AVERAGEIFS calculates the average for cells in a range that satisfy a set of conditions. Similar to SUMIFS, the range to average is passed as the first parameter.",
    "examples": [
      {
        "formula": "=AVERAGEIFS(C2:C10, A2:A10, \"Sales\", B2:B10, \">2025\")",
        "result": "42000",
        "explanation": "Averages salary column C for employees where Department is 'Sales' and Hire Year is greater than 2025."
      }
    ],
    "keywords": [
      "conditional average",
      "average if and",
      "mean criteria"
    ],
    "link": "https://support.microsoft.com/en-us/office/averageifs-function-48910c45-1fc0-4389-a028-f7c5c3001690"
  },
  {
    "name": "COUNT",
    "syntax": "COUNT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Counts how many numbers are in the list of arguments.",
    "longDescription": "COUNT counts the number of cells in a range that contain numeric values. It ignores text, error values, and empty cells.",
    "examples": [
      {
        "formula": "=COUNT(A2:A10)",
        "result": "7",
        "explanation": "If A2:A10 contains 7 numbers, 1 blank, and 1 text label, COUNT returns 7."
      }
    ],
    "keywords": [
      "count numbers",
      "numeric count",
      "tally"
    ],
    "link": "https://support.microsoft.com/en-us/office/count-function-a59cd7fc-b623-4d93-87a4-d23bf411294c"
  },
  {
    "name": "COUNTA",
    "syntax": "COUNTA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Counts how many cells are not empty in a range.",
    "longDescription": "COUNTA counts the number of non-blank cells. It tallies cells containing any data type, including text, numbers, formulas, boolean values, and even cells containing empty text strings (\"\"). Only completely empty cells are excluded.",
    "examples": [
      {
        "formula": "=COUNTA(A2:A10)",
        "result": "9",
        "explanation": "Counts all cells containing any input or formula in range A2:A10, returning 9 if no cells are empty."
      }
    ],
    "keywords": [
      "count cells",
      "non empty cells",
      "filled cells count",
      "tally values"
    ],
    "link": "https://support.microsoft.com/en-us/office/counta-function-7dc98875-d5c1-46f1-9a82-53f3219e2509"
  },
  {
    "name": "COUNTBLANK",
    "syntax": "COUNTBLANK(range)",
    "category": "Statistical",
    "shortDescription": "Counts the number of empty cells in a specified range.",
    "longDescription": "COUNTBLANK counts completely empty cells in a range, as well as cells containing formulas that evaluate to an empty string (\"\").",
    "examples": [
      {
        "formula": "=COUNTBLANK(A2:A10)",
        "result": "2",
        "explanation": "Returns the count of blank cells in the range."
      }
    ],
    "keywords": [
      "blank count",
      "empty cells",
      "count blank"
    ],
    "link": "https://support.microsoft.com/en-us/office/countblank-function-6a92d772-675c-4bee-b346-24af6bd3ac22"
  },
  {
    "name": "COUNTIF",
    "syntax": "COUNTIF(range, criteria)",
    "category": "Statistical",
    "shortDescription": "Counts the number of cells within a range that meet a single condition.",
    "longDescription": "COUNTIF tallies cells in a range that match a specific criteria (e.g. equal to a string, or matching mathematical inequalities).",
    "examples": [
      {
        "formula": "=COUNTIF(A2:A10, \">50\")",
        "result": "4",
        "explanation": "Counts how many cells in range A2:A10 hold values greater than 50."
      }
    ],
    "keywords": [
      "conditional count",
      "count matching",
      "criteria count"
    ],
    "link": "https://support.microsoft.com/en-us/office/use-the-countif-function-in-microsoft-excel-e0de10c6-f885-4e71-abb4-1f464816df34"
  },
  {
    "name": "COUNTIFS",
    "syntax": "COUNTIFS(criteria_range1, criteria1, [criteria_range2, criteria2], ...)",
    "category": "Statistical",
    "shortDescription": "Counts the number of cells within a range that meet multiple criteria.",
    "longDescription": "COUNTIFS counts rows that match one or more criteria. You specify ranges and conditions in pairs. Highly useful for building multi-layered counts without pivot tables.",
    "examples": [
      {
        "formula": "=COUNTIFS(A2:A10, \"Active\", B2:B10, \">100\")",
        "result": "3",
        "explanation": "Counts rows where status in column A is 'Active' and sales in column B are greater than 100."
      }
    ],
    "keywords": [
      "conditional count",
      "count if and",
      "match count",
      "tally matching"
    ],
    "link": "https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842"
  },
  {
    "name": "MAX",
    "syntax": "MAX(number1, [number2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the largest value in a set of values.",
    "longDescription": "MAX scans a range of numeric values and returns the highest number. Blank cells or text are ignored.",
    "examples": [
      {
        "formula": "=MAX(A2:A10)",
        "result": "980",
        "explanation": "Returns the maximum number found in range A2:A10."
      }
    ],
    "keywords": [
      "highest",
      "largest",
      "maximum value",
      "top value"
    ],
    "link": "https://support.microsoft.com/en-us/office/max-function-e0012414-9ac8-4b34-9a47-73e662c08098"
  },
  {
    "name": "MIN",
    "syntax": "MIN(number1, [number2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the smallest number in a set of values.",
    "longDescription": "MIN scans a range of numeric values and returns the lowest number. Blank cells or text are ignored.",
    "examples": [
      {
        "formula": "=MIN(A2:A10)",
        "result": "12",
        "explanation": "Returns the minimum number found in range A2:A10."
      }
    ],
    "keywords": [
      "lowest",
      "smallest",
      "minimum value",
      "bottom value"
    ],
    "link": "https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152"
  },
  {
    "name": "LARGE",
    "syntax": "LARGE(array, k)",
    "category": "Statistical",
    "shortDescription": "Returns the k-th largest value in a data set.",
    "longDescription": "LARGE retrieves the Nth highest value from a dataset (e.g. the 2nd highest, or 3rd highest price). Connects as a flexible alternative to MAX.",
    "examples": [
      {
        "formula": "=LARGE(A2:A10, 2)",
        "result": "85",
        "explanation": "Finds the 2nd largest value in range A2:A10."
      }
    ],
    "keywords": [
      "nth largest",
      "runner up",
      "rank top",
      "second highest"
    ],
    "link": "https://support.microsoft.com/en-us/office/large-function-3af0af19-1190-42bb-bb8b-01672ec00a64"
  },
  {
    "name": "SMALL",
    "syntax": "SMALL(array, k)",
    "category": "Statistical",
    "shortDescription": "Returns the k-th smallest value in a data set.",
    "longDescription": "SMALL retrieves the Nth lowest value from a dataset (e.g. the 2nd lowest price).",
    "examples": [
      {
        "formula": "=SMALL(A2:A10, 2)",
        "result": "15",
        "explanation": "Finds the 2nd smallest value in range A2:A10."
      }
    ],
    "keywords": [
      "nth smallest",
      "second lowest",
      "rank bottom"
    ],
    "link": "https://support.microsoft.com/en-us/office/small-function-17da8222-7c82-42b2-961b-14c45384df07"
  },
  {
    "name": "RANK",
    "syntax": "RANK(number, ref, [order])",
    "category": "Statistical",
    "shortDescription": "Returns the rank of a number in a list of numbers.",
    "longDescription": "RANK calculates the relative position/standing of a number compared to other numbers in the same list. Order determines descending (0) or ascending (1) ranking.",
    "examples": [
      {
        "formula": "=RANK(A2, A2:A10)",
        "result": "3",
        "explanation": "Returns the position rank of value A2 compared against all values in A2:A10."
      }
    ],
    "keywords": [
      "standing",
      "leaderboard",
      "rank value",
      "sort position"
    ],
    "link": "https://support.microsoft.com/en-us/office/rank-function-6a2fc49d-1831-4a03-9d8c-c279cf99f723"
  },
  {
    "name": "MEDIAN",
    "syntax": "MEDIAN(number1, [number2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the median of the given numbers.",
    "longDescription": "MEDIAN returns the middle number in a sorted list of values. If there is an even number of values, it averages the two middle numbers.",
    "examples": [
      {
        "formula": "=MEDIAN(1, 3, 9, 12, 15)",
        "result": "9",
        "explanation": "Returns the middle value (9)."
      }
    ],
    "keywords": [
      "median",
      "middle number",
      "statistical middle"
    ],
    "link": "https://support.microsoft.com/en-us/office/median-function-d0916313-4753-414c-8537-ce85bdd967d2"
  },
  {
    "name": "MODE",
    "syntax": "MODE(number1, [number2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the most common value in a data set.",
    "longDescription": "MODE identifies the value that repeats most frequently in a range. Succeeded by MODE.SNGL in modern Excel.",
    "examples": [
      {
        "formula": "=MODE(1, 2, 2, 3, 4)",
        "result": "2",
        "explanation": "Returns 2 because it appears twice, which is more than any other value."
      }
    ],
    "keywords": [
      "frequency",
      "most common",
      "repetitive value",
      "mode statistical"
    ],
    "link": "https://support.microsoft.com/en-us/office/mode-function-e45192ce-9122-4980-82ed-4bdc34973120"
  },
  {
    "name": "TODAY",
    "syntax": "TODAY()",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number of the current date.",
    "longDescription": "TODAY returns the current calendar date. This is a volatile function that updates itself automatically every time the worksheet recalculates.",
    "examples": [
      {
        "formula": "=TODAY()",
        "result": "2026-06-08",
        "explanation": "Returns the current date (dynamically changes day by day)."
      }
    ],
    "keywords": [
      "current date",
      "today date",
      "live date",
      "date now",
      "current day"
    ],
    "link": "https://support.microsoft.com/en-us/office/today-function-5eb3078d-a82c-4736-8930-2f51a028fdd9"
  },
  {
    "name": "NOW",
    "syntax": "NOW()",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number of the current date and time.",
    "longDescription": "NOW returns the current date and time. Volatile, updating on sheet calculation.",
    "examples": [
      {
        "formula": "=NOW()",
        "result": "2026-06-08 17:00",
        "explanation": "Returns the current calendar date and system clock time."
      }
    ],
    "keywords": [
      "current time",
      "date and time",
      "time stamp",
      "live clock"
    ],
    "link": "https://support.microsoft.com/en-us/office/now-function-3337fd29-145a-4347-b2e6-20c904739c46"
  },
  {
    "name": "DATE",
    "syntax": "DATE(year, month, day)",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number of a particular date.",
    "longDescription": "DATE builds a valid Excel date serial code based on individual year, month, and day inputs. Critical for safely constructing dates dynamically.",
    "examples": [
      {
        "formula": "=DATE(2026, 6, 8)",
        "result": "2026-06-08",
        "explanation": "Constructs the date object for June 8, 2026."
      }
    ],
    "keywords": [
      "build date",
      "make date",
      "create date reference",
      "year month day"
    ],
    "link": "https://support.microsoft.com/en-us/office/date-function-e36c0c8c-4104-49da-ab83-82328b832349"
  },
  {
    "name": "TIME",
    "syntax": "TIME(hour, minute, second)",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number of a particular time.",
    "longDescription": "TIME constructs a time decimal code from hour, minute, and second numbers.",
    "examples": [
      {
        "formula": "=TIME(14, 30, 0)",
        "result": "2:30 PM",
        "explanation": "Constructs the time code representing 2:30 PM."
      }
    ],
    "keywords": [
      "build time",
      "make time",
      "hours minutes seconds"
    ],
    "link": "https://support.microsoft.com/en-us/office/time-function-9a5aff99-8f7d-4611-845e-747d0b8d5457"
  },
  {
    "name": "YEAR",
    "syntax": "YEAR(serial_number)",
    "category": "Date & Time",
    "shortDescription": "Returns the year corresponding to a date.",
    "longDescription": "YEAR extracts the 4-digit year value (1900 to 9999) from a date serial number.",
    "examples": [
      {
        "formula": "=YEAR(TODAY())",
        "result": "2026",
        "explanation": "Extracts the year (2026) from today's date."
      }
    ],
    "keywords": [
      "extract year",
      "get year",
      "date year"
    ],
    "link": "https://support.microsoft.com/en-us/office/year-function-c64f017a-1354-490d-981f-578e8ec8d3b9"
  },
  {
    "name": "MONTH",
    "syntax": "MONTH(serial_number)",
    "category": "Date & Time",
    "shortDescription": "Returns the month of a date represented by a serial number.",
    "longDescription": "MONTH extracts the month number (1 for January to 12 for December) from a date serial.",
    "examples": [
      {
        "formula": "=MONTH(\"2026-06-08\")",
        "result": "6",
        "explanation": "Extracts the month index (6 for June)."
      }
    ],
    "keywords": [
      "extract month",
      "get month",
      "month index"
    ],
    "link": "https://support.microsoft.com/en-us/office/month-function-579a2881-199b-48b2-ab90-ddba0eba86e8"
  },
  {
    "name": "DAY",
    "syntax": "DAY(serial_number)",
    "category": "Date & Time",
    "shortDescription": "Returns the day of a date, represented by a number from 1 to 31.",
    "longDescription": "DAY extracts the day of the month (1 to 31) from a date serial code.",
    "examples": [
      {
        "formula": "=DAY(\"2026-06-08\")",
        "result": "8",
        "explanation": "Returns 8 representing the 8th day of the month."
      }
    ],
    "keywords": [
      "extract day",
      "day of month",
      "day date"
    ],
    "link": "https://support.microsoft.com/en-us/office/day-function-8a7d1cbb-6c7d-4ba1-8aea-25c134d03101"
  },
  {
    "name": "WEEKDAY",
    "syntax": "WEEKDAY(serial_number, [return_type])",
    "category": "Date & Time",
    "shortDescription": "Returns the day of the week corresponding to a date. The day is given as an integer, ranging from 1 (Sunday) to 7 (Saturday), by default.",
    "longDescription": "WEEKDAY calculates the day of the week index for a date. Return type allows shifting indices (e.g. Monday=1 to Sunday=7).",
    "examples": [
      {
        "formula": "=WEEKDAY(\"2026-06-08\")",
        "result": "2",
        "explanation": "Returns 2 representing Monday (since Sunday is 1 by default)."
      }
    ],
    "keywords": [
      "day of week",
      "weekday index",
      "sunday monday",
      "day index"
    ],
    "link": "https://support.microsoft.com/en-us/office/weekday-function-60e44483-2ed1-439f-8bd0-e404c190949a"
  },
  {
    "name": "WEEKNUM",
    "syntax": "WEEKNUM(serial_number, [return_type])",
    "category": "Date & Time",
    "shortDescription": "Returns the week number of a specific date in the year.",
    "longDescription": "WEEKNUM calculates the numerical week of the year (1 to 54) containing a date, starting from January 1st.",
    "examples": [
      {
        "formula": "=WEEKNUM(\"2026-06-08\")",
        "result": "24",
        "explanation": "Returns 24 representing the 24th week of the year 2026."
      }
    ],
    "keywords": [
      "week of year",
      "week number",
      "calendar week"
    ],
    "link": "https://support.microsoft.com/en-us/office/weeknum-function-e5c43a03-b4ab-426c-b411-b18c13c75340"
  },
  {
    "name": "NETWORKDAYS",
    "syntax": "NETWORKDAYS(start_date, end_date, [holidays])",
    "category": "Date & Time",
    "shortDescription": "Returns the number of whole working days between start_date and end_date.",
    "longDescription": "NETWORKDAYS calculates the net working days (excluding Saturdays and Sundays) between two dates. You can supply an optional list of holiday dates to exclude those from the working days count as well.",
    "examples": [
      {
        "formula": "=NETWORKDAYS(\"2026-06-01\", \"2026-06-15\")",
        "result": "11",
        "explanation": "Calculates the number of weekdays between the two dates (11 working days)."
      }
    ],
    "keywords": [
      "working days",
      "net workdays",
      "exclude weekends",
      "days count",
      "business days"
    ],
    "link": "https://support.microsoft.com/en-us/office/networkdays-function-48e717bf-a7a3-495f-969e-5005e3eb18e7"
  },
  {
    "name": "WORKDAY",
    "syntax": "WORKDAY(start_date, days, [holidays])",
    "category": "Date & Time",
    "shortDescription": "Returns a number that represents a date that is the indicated number of working days before or after start_date.",
    "longDescription": "WORKDAY shifts a date forward or backward by a specified number of working days, automatically skipping weekends and a custom holiday list. Essential for scheduling due dates.",
    "examples": [
      {
        "formula": "=WORKDAY(\"2026-06-08\", 5)",
        "result": "2026-06-15",
        "explanation": "Shifts 5 working days forward from Monday, June 8, arriving at Monday, June 15 (skipping the weekend)."
      }
    ],
    "keywords": [
      "shift workdays",
      "add business days",
      "milestone date",
      "deadline scheduler"
    ],
    "link": "https://support.microsoft.com/en-us/office/workday-function-f764a5b7-05fc-4494-9486-60d494efbf33"
  },
  {
    "name": "DATEDIF",
    "syntax": "DATEDIF(start_date, end_date, unit)",
    "category": "Date & Time",
    "shortDescription": "Calculates the number of days, months, or years between two dates.",
    "longDescription": "DATEDIF is a classic 'hidden' function in Excel (it doesn't appear in the auto-complete dropdown). It calculates the elapsed duration between two dates. The unit argument can be 'Y' (years), 'M' (months), 'D' (days), 'MD' (days ignoring months/years), 'YM' (months ignoring years), or 'YD' (days ignoring years).",
    "examples": [
      {
        "formula": "=DATEDIF(\"1995-10-15\", \"2026-06-08\", \"Y\")",
        "result": "30",
        "explanation": "Calculates the difference in full elapsed years between the two dates (e.g. for calculating age)."
      }
    ],
    "keywords": [
      "date difference",
      "age calculator",
      "elapsed time",
      "months between",
      "years between"
    ],
    "link": "https://support.microsoft.com/en-us/office/datedif-function-25dba1a4-2812-480b-84dd-8b32a451b35c"
  },
  {
    "name": "EDATE",
    "syntax": "EDATE(start_date, months)",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number that represents the date that is the indicated number of months before or after the start date.",
    "longDescription": "EDATE shifts a date forward or backward by a set number of months, landing on the same day of the month (e.g. A date on the 15th remains on the 15th).",
    "examples": [
      {
        "formula": "=EDATE(\"2026-06-08\", 3)",
        "result": "2026-09-08",
        "explanation": "Shifts the date forward exactly three months."
      }
    ],
    "keywords": [
      "add months",
      "shift date",
      "month offset"
    ],
    "link": "https://support.microsoft.com/en-us/office/edate-function-3c920eb2-6e66-44e7-a1f5-753ae47ee4f5"
  },
  {
    "name": "EOMONTH",
    "syntax": "EOMONTH(start_date, months)",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number for the last day of the month that is the indicated number of months before or after start_date.",
    "longDescription": "EOMONTH calculates the last day of a month. By specifying positive or negative month offsets, you can find the end of the current month, next month, or a prior month. Useful for billing and accounting periods.",
    "examples": [
      {
        "formula": "=EOMONTH(\"2026-06-08\", 0)",
        "result": "2026-06-30",
        "explanation": "Returns the end date of the current month (June 30, 2026)."
      },
      {
        "formula": "=EOMONTH(\"2026-06-08\", 1)",
        "result": "2026-07-31",
        "explanation": "Returns the end date of the following month (July 31, 2026)."
      }
    ],
    "keywords": [
      "end of month",
      "last day",
      "billing cycle",
      "due date month"
    ],
    "link": "https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628"
  },
  {
    "name": "YEARFRAC",
    "syntax": "YEARFRAC(start_date, end_date, [basis])",
    "category": "Date & Time",
    "shortDescription": "Calculates the fraction of the year represented by the number of whole days between start_date and end_date.",
    "longDescription": "YEARFRAC returns the elapsed year fraction as a decimal value (e.g. 0.5 for exactly half a year). Basis configures day-count conventions.",
    "examples": [
      {
        "formula": "=YEARFRAC(\"2026-01-01\", \"2026-07-01\")",
        "result": "0.5",
        "explanation": "Calculates the year fraction elapsed between January 1st and July 1st (0.5 or 50% of a year)."
      }
    ],
    "keywords": [
      "year fraction",
      "fractional year",
      "prorate",
      "interest fraction"
    ],
    "link": "https://support.microsoft.com/en-us/office/yearfrac-function-3844141e-c76d-4143-82b6-208454ddc6a8"
  },
  {
    "name": "ISBLANK",
    "syntax": "ISBLANK(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value refers to an empty cell.",
    "longDescription": "ISBLANK checks if a cell contains no content. If a cell contains a formula that evaluates to an empty string (\"\"), ISBLANK returns FALSE because the cell has a formula. It is strict about absolute emptiness.",
    "examples": [
      {
        "formula": "=ISBLANK(A2)",
        "result": "TRUE",
        "explanation": "If cell A2 is completely empty, returns TRUE."
      }
    ],
    "keywords": [
      "empty check",
      "is cell empty",
      "blank check",
      "validation check"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISERROR",
    "syntax": "ISERROR(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value refers to any error value.",
    "longDescription": "ISERROR returns TRUE if a cell evaluates to any error code, including #N/A, #VALUE!, #REF!, #DIV/0!, #NUM!, #NAME?, or #NULL!. Useful for building custom logical flags.",
    "examples": [
      {
        "formula": "=ISERROR(A2/B2)",
        "result": "FALSE",
        "explanation": "Returns TRUE if there's any math or reference error, FALSE if calculation succeeds."
      }
    ],
    "keywords": [
      "error check",
      "is error",
      "validation",
      "fault search"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISNA",
    "syntax": "ISNA(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value refers to the #N/A (value not available) error value.",
    "longDescription": "ISNA checks if a cell contains the specific #N/A error. Used for identifying failed search lookups.",
    "examples": [
      {
        "formula": "=ISNA(XLOOKUP(\"Invalid Product\", A2:A5, B2:B5))",
        "result": "TRUE",
        "explanation": "Evaluates to TRUE if XLOOKUP returns #N/A because the product was not found."
      }
    ],
    "keywords": [
      "is na error",
      "lookup failed check",
      "is na"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISNUMBER",
    "syntax": "ISNUMBER(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value is a number.",
    "longDescription": "ISNUMBER checks if a value is numeric. Text strings that look like numbers (e.g. \"12\") return FALSE unless parsed.",
    "examples": [
      {
        "formula": "=ISNUMBER(12.5)",
        "result": "TRUE",
        "explanation": "Returns TRUE since 12.5 is a number."
      }
    ],
    "keywords": [
      "is numeric",
      "check number",
      "is float",
      "is integer"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISTEXT",
    "syntax": "ISTEXT(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value is text.",
    "longDescription": "ISTEXT returns TRUE if a value is a string, including empty strings (\"\") generated by formulas. Numbers and booleans return FALSE.",
    "examples": [
      {
        "formula": "=ISTEXT(\"Rajat\")",
        "result": "TRUE",
        "explanation": "Returns TRUE since the input is a text string."
      }
    ],
    "keywords": [
      "is string",
      "check text",
      "validate string"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISNONTEXT",
    "syntax": "ISNONTEXT(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value is not text.",
    "longDescription": "ISNONTEXT returns TRUE if a value is anything *except* text (numbers, booleans, blank cells, errors).",
    "examples": [
      {
        "formula": "=ISNONTEXT(150)",
        "result": "TRUE",
        "explanation": "Returns TRUE since 150 is a number, not text."
      }
    ],
    "keywords": [
      "not text",
      "non text check",
      "is number or blank"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISLOGICAL",
    "syntax": "ISLOGICAL(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value is a logical value.",
    "longDescription": "ISLOGICAL checks if a cell contains a boolean value (either TRUE or FALSE).",
    "examples": [
      {
        "formula": "=ISLOGICAL(TRUE)",
        "result": "TRUE",
        "explanation": "Returns TRUE because the input is a boolean value."
      }
    ],
    "keywords": [
      "check boolean",
      "is boolean",
      "is true or false"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "TYPE",
    "syntax": "TYPE(value)",
    "category": "Information",
    "shortDescription": "Returns an integer representing the data type of a value.",
    "longDescription": "TYPE returns a numerical code representing data type: 1 = Number, 2 = Text, 4 = Logical (Boolean), 16 = Error, 64 = Array, 128 = Compound Reference.",
    "examples": [
      {
        "formula": "=TYPE(\"Hello\")",
        "result": "2",
        "explanation": "Returns 2 representing the Text data type."
      }
    ],
    "keywords": [
      "get data type",
      "type index",
      "value type"
    ],
    "link": "https://support.microsoft.com/en-us/office/type-function-45b4e688-4bc3-48b3-a105-ffa892995899"
  },
  {
    "name": "FILTER",
    "syntax": "FILTER(array, include, [if_empty])",
    "category": "Array & Dynamic",
    "shortDescription": "Filters an array or range based on a boolean array (criteria).",
    "longDescription": "FILTER is a dynamic array function that returns a spillable subset of a dataset. It filters rows or columns in a target array based on one or more logical conditions. If no rows match, it can return a custom value.",
    "examples": [
      {
        "formula": "=FILTER(A2:C10, B2:B10=\"Electronics\")",
        "result": "Spilled Array",
        "explanation": "Spills all columns in A2:C10 for rows where the category in column B is exactly 'Electronics'."
      }
    ],
    "keywords": [
      "filter table",
      "spill array",
      "dynamic search",
      "extract matching rows",
      "query"
    ],
    "link": "https://support.microsoft.com/en-us/office/filter-function-f4f7cb66-82eb-4767-8f7c-4877ad80c759"
  },
  {
    "name": "SORT",
    "syntax": "SORT(array, [sort_index], [sort_order], [by_col])",
    "category": "Array & Dynamic",
    "shortDescription": "Sorts the contents of a range or array.",
    "longDescription": "SORT is a dynamic array function that sorts a range of cells based on values in a specified column number. The sort order can be ascending (1) or descending (-1). Results automatically spill.",
    "examples": [
      {
        "formula": "=SORT(A2:C10, 3, -1)",
        "result": "Spilled Sorted Array",
        "explanation": "Sorts the table A2:C10 based on the 3rd column in descending order (highest to lowest)."
      }
    ],
    "keywords": [
      "sort range",
      "arrange rows",
      "ascending",
      "descending",
      "order table"
    ],
    "link": "https://support.microsoft.com/en-us/office/sort-function-22f63bd0-ccc8-492f-953d-c20e8e44b86c"
  },
  {
    "name": "SORTBY",
    "syntax": "SORTBY(array, by_array1, [sort_order1], [by_array2, sort_order2], ...)",
    "category": "Array & Dynamic",
    "shortDescription": "Sorts a range or array based on the values in a corresponding range or array.",
    "longDescription": "SORTBY sorts a range based on a separate independent array (or multiple arrays) rather than an index column inside the range itself.",
    "examples": [
      {
        "formula": "=SORTBY(A2:A10, B2:B10, 1)",
        "result": "Spilled List",
        "explanation": "Sorts names A2:A10 based on scores in B2:B10 in ascending order."
      }
    ],
    "keywords": [
      "sort by array",
      "external sort",
      "arrange list"
    ],
    "link": "https://support.microsoft.com/en-us/office/sortby-function-cd2d7a62-1b93-435c-b561-d6a35134f28f"
  },
  {
    "name": "UNIQUE",
    "syntax": "UNIQUE(array, [by_col], [exactly_once])",
    "category": "Array & Dynamic",
    "shortDescription": "Returns a list of unique values in a list or range.",
    "longDescription": "UNIQUE extracts all distinct values from a column or range, eliminating duplicates. It is a dynamic array function that automatically spills its results down to adjacent cells.",
    "examples": [
      {
        "formula": "=UNIQUE(A2:A10)",
        "result": "Spilled List",
        "explanation": "Returns a list of all distinct values from A2:A10, removing duplicates."
      }
    ],
    "keywords": [
      "distinct",
      "remove duplicates",
      "unique list",
      "deduplicate",
      "spill distinct"
    ],
    "link": "https://support.microsoft.com/en-us/office/unique-function-c5ab87fd-30a3-4ce9-9d1a-40204fb85e1e"
  },
  {
    "name": "SEQUENCE",
    "syntax": "SEQUENCE(rows, [columns], [start], [step])",
    "category": "Array & Dynamic",
    "shortDescription": "Generates a list of sequential numbers in an array, such as 1, 2, 3, 4.",
    "longDescription": "SEQUENCE dynamically builds a grid array of sequential numbers starting from a defined value and stepping by a set increment.",
    "examples": [
      {
        "formula": "=SEQUENCE(5, 1, 10, 5)",
        "result": "Spilled array {10;15;20;25;30}",
        "explanation": "Generates a vertical list of 5 numbers starting at 10, incrementing by 5."
      }
    ],
    "keywords": [
      "number sequence",
      "generate grid",
      "sequential numbers",
      "auto increment"
    ],
    "link": "https://support.microsoft.com/en-us/office/sequence-function-57467a98-57e0-4817-9f14-2eb78519ca90"
  },
  {
    "name": "RANDARRAY",
    "syntax": "RANDARRAY([rows], [columns], [min], [max], [integer])",
    "category": "Array & Dynamic",
    "shortDescription": "Returns an array of random numbers between 0 and 1, or between a min and max value.",
    "longDescription": "RANDARRAY generates a matrix grid of random numbers (either decimal or integer) within defined limits. Spills results.",
    "examples": [
      {
        "formula": "=RANDARRAY(3, 3, 1, 10, TRUE)",
        "result": "3x3 Grid",
        "explanation": "Generates a 3x3 grid of random integers between 1 and 10."
      }
    ],
    "keywords": [
      "random matrix",
      "random grid",
      "bulk random",
      "simulation"
    ],
    "link": "https://support.microsoft.com/en-us/office/randarray-function-21261e55-3bec-4885-86a6-8b0a47fd4d33"
  },
  {
    "name": "VSTACK",
    "syntax": "VSTACK(array1, array2, ...)",
    "category": "Array & Dynamic",
    "shortDescription": "Appends arrays vertically in sequence to return a larger array.",
    "longDescription": "VSTACK stacks ranges or arrays on top of each other, aligning columns. Extremely powerful for consolidating tables from different sheets.",
    "examples": [
      {
        "formula": "=VSTACK(Sheet1!A2:C5, Sheet2!A2:C5)",
        "result": "Combined Rows",
        "explanation": "Appends the rows of Sheet2 below Sheet1's rows into a single continuous spilled array."
      }
    ],
    "keywords": [
      "vertical stack",
      "append tables",
      "combine sheets",
      "stack rows"
    ],
    "link": "https://support.microsoft.com/en-us/office/vstack-function-a4b86897-be0f-48fc-adca-fcc10d795a9c"
  },
  {
    "name": "HSTACK",
    "syntax": "HSTACK(array1, array2, ...)",
    "category": "Array & Dynamic",
    "shortDescription": "Appends arrays horizontally in sequence to return a larger array.",
    "longDescription": "HSTACK combines ranges side-by-side (column-wise). Merges columns from separate arrays.",
    "examples": [
      {
        "formula": "=HSTACK(A2:A10, C2:C10)",
        "result": "Combined Cols",
        "explanation": "Stitches columns A and C together into a 2-column spilled array, ignoring column B."
      }
    ],
    "keywords": [
      "horizontal stack",
      "stitch columns",
      "combine side by side"
    ],
    "link": "https://support.microsoft.com/en-us/office/hstack-function-98c4ab76-10fe-4b4f-8d5f-af1c125fe8c2"
  },
  {
    "name": "TOCOL",
    "syntax": "TOCOL(array, [ignore], [scan_by_column])",
    "category": "Array & Dynamic",
    "shortDescription": "Returns the array as a single column.",
    "longDescription": "TOCOL flattens a multi-row/multi-column grid into a single vertical column list. Ignore parameter allows skipping blanks or errors.",
    "examples": [
      {
        "formula": "=TOCOL(A2:C5, 1)",
        "result": "Single Column",
        "explanation": "Flattens range A2:C5 into a single column, ignoring all blank cells (1)."
      }
    ],
    "keywords": [
      "flatten grid",
      "matrix to list",
      "grid to column"
    ],
    "link": "https://support.microsoft.com/en-us/office/tocol-function-22839d9b-0b55-4fc1-b4e6-2761f8f122ed"
  },
  {
    "name": "TOROW",
    "syntax": "TOROW(array, [ignore], [scan_by_column])",
    "category": "Array & Dynamic",
    "shortDescription": "Returns the array as a single row.",
    "longDescription": "TOROW flattens a multi-row/multi-column grid into a single horizontal row.",
    "examples": [
      {
        "formula": "=TOROW(A2:C2)",
        "result": "Single Row",
        "explanation": "Flattens the range into a single row list."
      }
    ],
    "keywords": [
      "flatten horizontal",
      "grid to row"
    ],
    "link": "https://support.microsoft.com/en-us/office/torow-function-b90d0964-a7d9-44b7-816b-ffa5c2fe2289"
  },
  {
    "name": "CHOOSECOLS",
    "syntax": "CHOOSECOLS(array, col_num1, [col_num2], ...)",
    "category": "Array & Dynamic",
    "shortDescription": "Returns the specified columns from an array.",
    "longDescription": "CHOOSECOLS extracts specific columns from a table by their numerical index (e.g. 1 for first column, 3 for third column).",
    "examples": [
      {
        "formula": "=CHOOSECOLS(A2:E10, 1, 5)",
        "result": "Columns A and E",
        "explanation": "Returns a table containing only the 1st (A) and 5th (E) columns of the range."
      }
    ],
    "keywords": [
      "extract columns",
      "column picker",
      "select fields"
    ],
    "link": "https://support.microsoft.com/en-us/office/choosecols-function-bf117976-2722-4466-9b9a-1c01ed9aebff"
  },
  {
    "name": "CHOOSEROWS",
    "syntax": "CHOOSEROWS(array, row_num1, [row_num2], ...)",
    "category": "Array & Dynamic",
    "shortDescription": "Returns the specified rows from an array.",
    "longDescription": "CHOOSEROWS extracts specific rows from an array by index numbers.",
    "examples": [
      {
        "formula": "=CHOOSEROWS(A2:C10, 1, 5)",
        "result": "Rows 2 and 6",
        "explanation": "Extracts the 1st and 5th rows from the referenced range."
      }
    ],
    "keywords": [
      "extract rows",
      "row picker",
      "select lines"
    ],
    "link": "https://support.microsoft.com/en-us/office/chooserows-function-51ace882-9bab-4a44-9625-7274ef7507a3"
  },
  {
    "name": "LET",
    "syntax": "LET(name1, value1, [name2, value2], ..., calculation)",
    "category": "Array & Dynamic",
    "shortDescription": "Assigns names to calculation results. This allows storing intermediate calculations, values, or defining names inside a formula.",
    "longDescription": "LET enables you to declare variables inside a formula, compute their values once, and then reference them multiple times. This dramatically improves performance for complex formulas (by avoiding duplicate calculations) and makes them much easier to read and debug.",
    "examples": [
      {
        "formula": "=LET(x, SUM(A2:A10), x * 0.1)",
        "result": "150",
        "explanation": "Defines a variable 'x' equal to the sum of A2:A10, then performs the final calculation (x * 0.1)."
      },
      {
        "formula": "=LET(sales, C2:C100, avg, AVERAGE(sales), FILTER(sales, sales > avg))",
        "result": "Spilled Values",
        "explanation": "Stores sales and average values, then filters the sales array to return only those above the average, calculating the average only once."
      }
    ],
    "keywords": [
      "variables",
      "define variables",
      "formula optimization",
      "clean formula",
      "store calculation"
    ],
    "link": "https://support.microsoft.com/en-us/office/let-function-34842dd8-b92b-4d3f-b325-b8b8f9908999"
  },
  {
    "name": "LAMBDA",
    "syntax": "LAMBDA([parameter1, parameter2, ...], calculation)",
    "category": "Array & Dynamic",
    "shortDescription": "Creates custom, reusable functions and calls them by a friendly name.",
    "longDescription": "LAMBDA allows you to create your own custom functions without using VBA or macros. Once created, you can save a LAMBDA function in the Name Manager and call it like a native Excel function.",
    "examples": [
      {
        "formula": "=LET(C_TO_F, LAMBDA(c, c * 9/5 + 32), C_TO_F(25))",
        "result": "77",
        "explanation": "Creates an inline function C_TO_F that converts Celsius to Fahrenheit, and evaluates it with input 25."
      }
    ],
    "keywords": [
      "custom function",
      "create formula",
      "reusable function",
      "programming excel",
      "user defined function"
    ],
    "link": "https://support.microsoft.com/en-us/office/lambda-function-bd212d27-1cd1-4321-a34a-ccbf254b8b67"
  },
  {
    "name": "PMT",
    "syntax": "PMT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Calculates the payment for a loan based on constant payments and a constant interest rate.",
    "longDescription": "PMT calculates periodic payments (e.g. monthly mortgage payments) for a loan or mortgage, factoring in rate, total periods (NPER), and principal loan value (PV). Output is represented as negative representing cash outflow.",
    "examples": [
      {
        "formula": "=PMT(0.05/12, 36, 10000)",
        "result": "-$299.71",
        "explanation": "Calculates the monthly payment for a 3-year, $10,000 loan at 5% annual interest."
      }
    ],
    "keywords": [
      "loan payment",
      "mortgage payment",
      "finance",
      "debt calculator",
      "interest payment"
    ],
    "link": "https://support.microsoft.com/en-us/office/pmt-function-0214da64-9a63-4996-bc20-214433fa6441"
  },
  {
    "name": "FV",
    "syntax": "FV(rate, nper, pmt, [pv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the future value of an investment based on periodic, constant payments and a constant interest rate.",
    "longDescription": "FV computes the future accumulated value of an investment or savings scheme, given standard periodic payments and interest rate.",
    "examples": [
      {
        "formula": "=FV(0.06/12, 120, -100)",
        "result": "$16,387.93",
        "explanation": "Calculates the future value of saving $100/month for 10 years at 6% annual interest."
      }
    ],
    "keywords": [
      "future value",
      "savings tracker",
      "investment returns",
      "interest compound"
    ],
    "link": "https://support.microsoft.com/en-us/office/fv-function-2eef9f44-a084-4c61-bdd8-4fe4bb1b71b3"
  },
  {
    "name": "PV",
    "syntax": "PV(rate, nper, pmt, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the present value of an investment.",
    "longDescription": "PV determines the current value of a series of future payments. Incorporates time-value-of-money concepts.",
    "examples": [
      {
        "formula": "=PV(0.05, 10, -1000)",
        "result": "$7,721.73",
        "explanation": "Calculates the lump-sum equivalent today of receiving $1,000/year for 10 years at 5% discount rate."
      }
    ],
    "keywords": [
      "present value",
      "discount cash",
      "current investment value",
      "worth today"
    ],
    "link": "https://support.microsoft.com/en-us/office/pv-function-23879d31-0e02-4321-be01-da16e8168cbd"
  },
  {
    "name": "NPV",
    "syntax": "NPV(rate, value1, [value2], ...)",
    "category": "Financial",
    "shortDescription": "Returns the net present value of an investment based on a series of periodic cash flows and a discount rate.",
    "longDescription": "NPV calculates the net present value of an investment by using a discount rate and a series of future payments (negative values) and income (positive values).",
    "examples": [
      {
        "formula": "=NPV(0.08, -10000, 3000, 4200, 6800)",
        "result": "$1,188.44",
        "explanation": "Calculates the net present value of a $10,000 project returning cash flows in years 1-3 at 8% cost of capital."
      }
    ],
    "keywords": [
      "net present value",
      "project finance",
      "cash flows",
      "investment decision"
    ],
    "link": "https://support.microsoft.com/en-us/office/npv-function-8672cb67-2576-4d07-b67b-ac28acf2a568"
  },
  {
    "name": "IRR",
    "syntax": "IRR(values, [guess])",
    "category": "Financial",
    "shortDescription": "Returns the internal rate of return for a series of cash flows.",
    "longDescription": "IRR calculates the interest rate received for an investment consisting of payments (negative values) and income (positive values) occurring at regular periods.",
    "examples": [
      {
        "formula": "=IRR(A2:A6)",
        "result": "12.3%",
        "explanation": "Calculates the internal rate of return of the series of cash flows listed in cells A2 through A6."
      }
    ],
    "keywords": [
      "internal rate of return",
      "irr finance",
      "yield rate",
      "project profitability"
    ],
    "link": "https://support.microsoft.com/en-us/office/irr-function-64925eaa-9988-495b-b290-3ad0c163c1bc"
  },
  {
    "name": "RATE",
    "syntax": "RATE(nper, pmt, pv, [fv], [type], [guess])",
    "category": "Financial",
    "shortDescription": "Returns the interest rate per period of an annuity.",
    "longDescription": "RATE calculates the periodic interest rate required to pay off a loan or reach a target investment sum.",
    "examples": [
      {
        "formula": "=RATE(36, -300, 10000) * 12",
        "result": "5.17%",
        "explanation": "Calculates the annual interest rate of a 36-month loan of $10,000 with monthly payments of $300."
      }
    ],
    "keywords": [
      "get interest rate",
      "loan rate",
      "finance yield"
    ],
    "link": "https://support.microsoft.com/en-us/office/rate-function-9f665657-4a7e-4bb7-a030-83fc59e748ce"
  },
  {
    "name": "NPER",
    "syntax": "NPER(rate, pmt, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the number of periods for an investment.",
    "longDescription": "NPER returns the total number of payment periods (months, quarters, years) required to pay off a debt or reach a savings target at a constant rate.",
    "examples": [
      {
        "formula": "=NPER(0.06/12, -150, 5000)",
        "result": "36.5",
        "explanation": "Calculates months required to pay off a $5,000 debt making $150 payments at 6% annual interest."
      }
    ],
    "keywords": [
      "loan periods",
      "repayment months",
      "time to payoff"
    ],
    "link": "https://support.microsoft.com/en-us/office/nper-function-240535b5-6653-4d2d-bfcf-b6a38151d815"
  },
  {
    "name": "ACCRINT",
    "syntax": "ACCRINT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the accrued interest for a security that pays periodic interest.",
    "longDescription": "Returns the accrued interest for a security that pays periodic interest. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ACCRINT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ACCRINT: returns the accrued interest for a security that pays periodic interest."
      }
    ],
    "keywords": [
      "accrint",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/accrint-function-fe45d089-6722-4fb3-9379-e1f911d8dc74"
  },
  {
    "name": "ACCRINTM",
    "syntax": "ACCRINTM(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the accrued interest for a security that pays interest at maturity.",
    "longDescription": "Returns the accrued interest for a security that pays interest at maturity. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ACCRINTM(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ACCRINTM: returns the accrued interest for a security that pays interest at maturity."
      }
    ],
    "keywords": [
      "accrintm",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/accrintm-function-f62f01f9-5754-4cc4-805b-0e70199328a7"
  },
  {
    "name": "ACOS",
    "syntax": "ACOS(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the arccosine of a number.",
    "longDescription": "Returns the arccosine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ACOS(0.5)",
        "result": "1.0472",
        "explanation": "Calculates the acos value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "acos",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/acos-function-cb73173f-d089-4582-afa1-76e5524b5d5b"
  },
  {
    "name": "ACOSH",
    "syntax": "ACOSH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the inverse hyperbolic cosine of a number.",
    "longDescription": "Returns the inverse hyperbolic cosine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ACOSH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the acosh value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "acosh",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/acosh-function-e3992cc1-103f-4e72-9f04-624b9ef5ebfe"
  },
  {
    "name": "ACOT",
    "syntax": "ACOT(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the arccotangent of a number.",
    "longDescription": "Returns the arccotangent of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ACOT(0.5)",
        "result": "0.5",
        "explanation": "Calculates the acot value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "acot",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/acot-function-dc7e5008-fe6b-402e-bdd6-2eea8383d905"
  },
  {
    "name": "ACOTH",
    "syntax": "ACOTH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic arccotangent of a number.",
    "longDescription": "Returns the hyperbolic arccotangent of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ACOTH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the acoth value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "acoth",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/acoth-function-cc49480f-f684-4171-9fc5-73e4e852300f"
  },
  {
    "name": "AGGREGATE",
    "syntax": "AGGREGATE(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns an aggregate in a list or database.",
    "longDescription": "Returns an aggregate in a list or database. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=AGGREGATE(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function AGGREGATE to calculate: returns an aggregate in a list or database."
      }
    ],
    "keywords": [
      "aggregate",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/aggregate-function-43b9278e-6aa7-4f17-92b6-e19993fa26df"
  },
  {
    "name": "ADDRESS",
    "syntax": "ADDRESS(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a reference as text to a single cell in a worksheet.",
    "longDescription": "Returns a reference as text to a single cell in a worksheet. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ADDRESS(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using ADDRESS: returns a reference as text to a single cell in a worksheet."
      }
    ],
    "keywords": [
      "address",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/address-function-d0c26c0d-3991-446b-8de4-ab46431d4f89"
  },
  {
    "name": "AMORDEGRC",
    "syntax": "AMORDEGRC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the depreciation for each accounting period by using a depreciation coefficient.",
    "longDescription": "Returns the depreciation for each accounting period by using a depreciation coefficient. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=AMORDEGRC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using AMORDEGRC: returns the depreciation for each accounting period by using a depreciation coefficient."
      }
    ],
    "keywords": [
      "amordegrc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/amordegrc-function-a14d0ca1-64a4-42eb-9b3d-b0dededf9e51"
  },
  {
    "name": "AMORLINC",
    "syntax": "AMORLINC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the depreciation for each accounting period.",
    "longDescription": "Returns the depreciation for each accounting period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=AMORLINC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using AMORLINC: returns the depreciation for each accounting period."
      }
    ],
    "keywords": [
      "amorlinc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/amorlinc-function-7d417b45-f7f5-4dba-a0a5-3451a81079a8"
  },
  {
    "name": "ARABIC",
    "syntax": "ARABIC(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Converts a Roman number to Arabic, as a number.",
    "longDescription": "Converts a Roman number to Arabic, as a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ARABIC(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function ARABIC to calculate: converts a roman number to arabic, as a number."
      }
    ],
    "keywords": [
      "arabic",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/arabic-function-9a8da418-c17b-4ef9-a657-9370a30a674f"
  },
  {
    "name": "AREAS",
    "syntax": "AREAS(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the number of areas in a reference.",
    "longDescription": "Returns the number of areas in a reference. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=AREAS(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using AREAS: returns the number of areas in a reference."
      }
    ],
    "keywords": [
      "areas",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/areas-function-8392ba32-7a41-43b3-96b0-3695d2ec6152"
  },
  {
    "name": "ARRAYTOTEXT",
    "syntax": "ARRAYTOTEXT(array, [format])",
    "category": "Text",
    "shortDescription": "Returns an array of text values from any specified range.",
    "longDescription": "Returns an array of text values from any specified range. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ARRAYTOTEXT(A1:B2)",
        "result": "\"1, 2, 3, 4\"",
        "explanation": "Converts the array of cells into a comma-delimited text list."
      }
    ],
    "keywords": [
      "arraytotext",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/arraytotext-function-9cdcad46-2fa5-4c6b-ac92-14e7bc862b8b"
  },
  {
    "name": "ASC",
    "syntax": "ASC(text_string, [args])",
    "category": "Text",
    "shortDescription": "Changes full-width (double-byte) English letters or katakana within a character string to half-width (single-byte) characters.",
    "longDescription": "Changes full-width (double-byte) English letters or katakana within a character string to half-width (single-byte) characters. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ASC(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function ASC to the text string: changes full-width (double-byte) english letters or katakana within a character string to half-width (single-byte) characters."
      }
    ],
    "keywords": [
      "asc",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/asc-function-0b6abf1c-c663-4004-a964-ebc00b723266"
  },
  {
    "name": "ASIN",
    "syntax": "ASIN(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the arcsine of a number.",
    "longDescription": "Returns the arcsine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ASIN(0.5)",
        "result": "0.5236",
        "explanation": "Calculates the asin value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "asin",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/asin-function-81fb95e5-6d6f-48c4-bc45-58f955c6d347"
  },
  {
    "name": "ASINH",
    "syntax": "ASINH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the inverse hyperbolic sine of a number.",
    "longDescription": "Returns the inverse hyperbolic sine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ASINH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the asinh value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "asinh",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/asinh-function-4e00475a-067a-43cf-926a-765b0249717c"
  },
  {
    "name": "ATAN",
    "syntax": "ATAN(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the arctangent of a number.",
    "longDescription": "Returns the arctangent of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ATAN(0.5)",
        "result": "0.4636",
        "explanation": "Calculates the atan value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "atan",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/atan-function-50746fa8-630a-406b-81d0-4a2aed395543"
  },
  {
    "name": "ATAN2",
    "syntax": "ATAN2(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the arctangent from x- and y-coordinates.",
    "longDescription": "Returns the arctangent from x- and y-coordinates. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ATAN2(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function ATAN2 to calculate: returns the arctangent from x- and y-coordinates."
      }
    ],
    "keywords": [
      "atan2",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/atan2-function-c04592ab-b9e3-4908-b428-c96b3a565033"
  },
  {
    "name": "ATANH",
    "syntax": "ATANH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the inverse hyperbolic tangent of a number.",
    "longDescription": "Returns the inverse hyperbolic tangent of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ATANH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the atanh value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "atanh",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/atanh-function-3cd65768-0de7-4f1d-b312-d01c8c930d90"
  },
  {
    "name": "AVEDEV",
    "syntax": "AVEDEV(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the average of the absolute deviations of data points from their mean.",
    "longDescription": "Returns the average of the absolute deviations of data points from their mean. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=AVEDEV(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function AVEDEV over the given cell values: returns the average of the absolute deviations of data points from their mean."
      }
    ],
    "keywords": [
      "avedev",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/avedev-function-58fe8d65-2a84-4dc7-8052-f3f87b5c6639"
  },
  {
    "name": "AVERAGEA",
    "syntax": "AVERAGEA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the average of its arguments, including numbers, text, and logical values.",
    "longDescription": "Returns the average of its arguments, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=AVERAGEA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function AVERAGEA over the given cell values: returns the average of its arguments, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "averagea",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/averagea-function-f5f84098-d453-4f4c-bbba-3d2c66356091"
  },
  {
    "name": "BAHTTEXT",
    "syntax": "BAHTTEXT(text_string, [args])",
    "category": "Text",
    "shortDescription": "Converts a number to text, using the ß (baht) currency format.",
    "longDescription": "Converts a number to text, using the ß (baht) currency format. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BAHTTEXT(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function BAHTTEXT to the text string: converts a number to text, using the ß (baht) currency format."
      }
    ],
    "keywords": [
      "bahttext",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bahttext-function-5ba4d0b4-abd3-4325-8d22-7a92d59aab9c"
  },
  {
    "name": "BASE",
    "syntax": "BASE(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Converts a number into a text representation with the given radix (base).",
    "longDescription": "Converts a number into a text representation with the given radix (base). Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BASE(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function BASE to calculate: converts a number into a text representation with the given radix (base)."
      }
    ],
    "keywords": [
      "base",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/base-function-2ef61411-aee9-4f29-a811-1c42456c6342"
  },
  {
    "name": "BESSELI",
    "syntax": "BESSELI(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the modified Bessel function In(x).",
    "longDescription": "Returns the modified Bessel function In(x). Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BESSELI(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function BESSELI over the given cell values: returns the modified bessel function in(x)."
      }
    ],
    "keywords": [
      "besseli",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/besseli-function-8d33855c-9a8d-444b-98e0-852267b1c0df"
  },
  {
    "name": "BESSELJ",
    "syntax": "BESSELJ(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the Bessel function Jn(x).",
    "longDescription": "Returns the Bessel function Jn(x). Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BESSELJ(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function BESSELJ over the given cell values: returns the bessel function jn(x)."
      }
    ],
    "keywords": [
      "besselj",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/besselj-function-839cb181-48de-408b-9d80-bd02982d94f7"
  },
  {
    "name": "BESSELK",
    "syntax": "BESSELK(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the modified Bessel function Kn(x).",
    "longDescription": "Returns the modified Bessel function Kn(x). Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BESSELK(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function BESSELK over the given cell values: returns the modified bessel function kn(x)."
      }
    ],
    "keywords": [
      "besselk",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/besselk-function-606d11bc-06d3-4d53-9ecb-2803e2b90b70"
  },
  {
    "name": "BESSELY",
    "syntax": "BESSELY(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the Bessel function Yn(x).",
    "longDescription": "Returns the Bessel function Yn(x). Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BESSELY(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function BESSELY over the given cell values: returns the bessel function yn(x)."
      }
    ],
    "keywords": [
      "bessely",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bessely-function-f3a356b3-da89-42c3-8974-2da54d6353a2"
  },
  {
    "name": "BETADIST",
    "syntax": "BETADIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the beta cumulative distribution function.",
    "longDescription": "Returns the beta cumulative distribution function. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BETADIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the beta cumulative distribution function."
      }
    ],
    "keywords": [
      "betadist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/betadist-function-49f1b9a9-a5da-470f-8077-5f1730b5fd47"
  },
  {
    "name": "BETA.DIST",
    "syntax": "BETA.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the beta cumulative distribution function.",
    "longDescription": "Returns the beta cumulative distribution function. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BETA.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the beta cumulative distribution function."
      }
    ],
    "keywords": [
      "beta.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/beta-dist-function-11188c9c-780a-42c7-ba43-9ecb5a878d31"
  },
  {
    "name": "BETAINV",
    "syntax": "BETAINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the cumulative distribution function for a specified beta distribution.",
    "longDescription": "Returns the inverse of the cumulative distribution function for a specified beta distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BETAINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the cumulative distribution function for a specified beta distribution."
      }
    ],
    "keywords": [
      "betainv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/betainv-function-8b914ade-b902-43c1-ac9c-c05c54f10d6c"
  },
  {
    "name": "BETA.INVN",
    "syntax": "BETA.INVN(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the cumulative distribution function for a specified beta distribution.",
    "longDescription": "Returns the inverse of the cumulative distribution function for a specified beta distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BETA.INVN(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the cumulative distribution function for a specified beta distribution."
      }
    ],
    "keywords": [
      "beta.invn",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/beta-inv-function-e84cb8aa-8df0-4cf6-9892-83a341d252eb"
  },
  {
    "name": "BIN2DEC",
    "syntax": "BIN2DEC(number)",
    "category": "Information",
    "shortDescription": "Converts a binary number to decimal.",
    "longDescription": "Converts a binary number to decimal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BIN2DEC(1010)",
        "result": "10",
        "explanation": "Converts the bin representation of 1010 to its decimal equivalent (10)."
      }
    ],
    "keywords": [
      "bin2dec",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bin2dec-function-63905b57-b3a0-453d-99f4-647bb519cd6c"
  },
  {
    "name": "BIN2HEX",
    "syntax": "BIN2HEX(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a binary number to hexadecimal.",
    "longDescription": "Converts a binary number to hexadecimal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BIN2HEX(10)",
        "result": "\"A\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in hex."
      }
    ],
    "keywords": [
      "bin2hex",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bin2hex-function-0375e507-f5e5-4077-9af8-28d84f9f41cc"
  },
  {
    "name": "BIN2OCT",
    "syntax": "BIN2OCT(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a binary number to octal.",
    "longDescription": "Converts a binary number to octal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BIN2OCT(10)",
        "result": "\"12\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in oct."
      }
    ],
    "keywords": [
      "bin2oct",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bin2oct-function-0a4e01ba-ac8d-4158-9b29-16c25c4c23fd"
  },
  {
    "name": "BINOMDIST",
    "syntax": "BINOMDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the individual term binomial distribution probability.",
    "longDescription": "Returns the individual term binomial distribution probability. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BINOMDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the individual term binomial distribution probability."
      }
    ],
    "keywords": [
      "binomdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/binomdist-function-506a663e-c4ca-428d-b9a8-05583d68789c"
  },
  {
    "name": "BINOM.DIST",
    "syntax": "BINOM.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the individual term binomial distribution probability.",
    "longDescription": "Returns the individual term binomial distribution probability. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BINOM.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the individual term binomial distribution probability."
      }
    ],
    "keywords": [
      "binom.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/binom-dist-function-c5ae37b6-f39c-4be2-94c2-509a1480770c"
  },
  {
    "name": "BINOM.DIST.RANGE",
    "syntax": "BINOM.DIST.RANGE(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the probability of a trial result using a binomial distribution.",
    "longDescription": "Returns the probability of a trial result using a binomial distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BINOM.DIST.RANGE(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the probability of a trial result using a binomial distribution."
      }
    ],
    "keywords": [
      "binom.dist.range",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/binom-dist-range-function-17331329-74c7-4053-bb4c-6653a7421595"
  },
  {
    "name": "BINOM.INV",
    "syntax": "BINOM.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value.",
    "longDescription": "Returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BINOM.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value."
      }
    ],
    "keywords": [
      "binom.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/binom-inv-function-80a0370c-ada6-49b4-83e7-05a91ba77ac9"
  },
  {
    "name": "BITAND",
    "syntax": "BITAND(number1, number2)",
    "category": "Information",
    "shortDescription": "Returns a 'Bitwise And' of two numbers.",
    "longDescription": "Returns a 'Bitwise And' of two numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BITAND(9, 5)",
        "result": "1",
        "explanation": "Calculates the bitwise AND of 9 (1001 in binary) and 5 (0101 in binary), resulting in 1."
      }
    ],
    "keywords": [
      "bitand",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bitand-function-8a2be3d7-91c3-4b48-9517-64548008563a"
  },
  {
    "name": "BITLSHIFT",
    "syntax": "BITLSHIFT(number, shift_amount)",
    "category": "Information",
    "shortDescription": "Returns a value number shifted left by shift_amount bits.",
    "longDescription": "Returns a value number shifted left by shift_amount bits. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BITLSHIFT(4, 2)",
        "result": "16",
        "explanation": "Shifts the bits of the number 4 (0100 in binary) by 2 positions to the left, resulting in 16."
      }
    ],
    "keywords": [
      "bitlshift",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bitlshift-function-c55bb27e-cacd-4c7c-b258-d80861a03c9c"
  },
  {
    "name": "BITOR",
    "syntax": "BITOR(number1, number2)",
    "category": "Information",
    "shortDescription": "Returns a bitwise OR of 2 numbers.",
    "longDescription": "Returns a bitwise OR of 2 numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BITOR(9, 5)",
        "result": "13",
        "explanation": "Calculates the bitwise OR of 9 (1001 in binary) and 5 (0101 in binary), resulting in 13."
      }
    ],
    "keywords": [
      "bitor",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bitor-function-f6ead5c8-5b98-4c9e-9053-8ad5234919b2"
  },
  {
    "name": "BITRSHIFT",
    "syntax": "BITRSHIFT(number, shift_amount)",
    "category": "Information",
    "shortDescription": "Returns a value number shifted right by shift_amount bits.",
    "longDescription": "Returns a value number shifted right by shift_amount bits. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BITRSHIFT(4, 2)",
        "result": "1",
        "explanation": "Shifts the bits of the number 4 (0100 in binary) by 2 positions to the right, resulting in 1."
      }
    ],
    "keywords": [
      "bitrshift",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bitrshift-function-274d6996-f42c-4743-abdb-4ff95351222c"
  },
  {
    "name": "BITXOR",
    "syntax": "BITXOR(number1, number2)",
    "category": "Information",
    "shortDescription": "Returns a bitwise 'Exclusive Or' of two numbers.",
    "longDescription": "Returns a bitwise 'Exclusive Or' of two numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BITXOR(9, 5)",
        "result": "12",
        "explanation": "Calculates the bitwise XOR of 9 (1001 in binary) and 5 (0101 in binary), resulting in 12."
      }
    ],
    "keywords": [
      "bitxor",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bitxor-function-c81306a1-03f9-4e89-85ac-b86c3cba10e4"
  },
  {
    "name": "BYCOL",
    "syntax": "BYCOL(value1, [value2], ...)",
    "category": "Logical",
    "shortDescription": "Applies a LAMBDA to each column and returns an array of the results.",
    "longDescription": "Applies a LAMBDA to each column and returns an array of the results. Classified under Microsoft Excel Logical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BYCOL(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function BYCOL over the given cell values: applies a lambda to each column and returns an array of the results."
      }
    ],
    "keywords": [
      "bycol",
      "logical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/bycol-function-58463999-7de5-49ce-8f38-b7f7a2192bfb"
  },
  {
    "name": "BYROW",
    "syntax": "BYROW(value1, [value2], ...)",
    "category": "Logical",
    "shortDescription": "Applies a LAMBDA to each row and returns an array of the results.",
    "longDescription": "Applies a LAMBDA to each row and returns an array of the results. Classified under Microsoft Excel Logical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=BYROW(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function BYROW over the given cell values: applies a lambda to each row and returns an array of the results."
      }
    ],
    "keywords": [
      "byrow",
      "logical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/byrow-function-2e04c677-78c8-4e6b-8c10-a4602f2602bb"
  },
  {
    "name": "CALL",
    "syntax": "CALL(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Calls a procedure in a dynamic link library or code resource.",
    "longDescription": "Calls a procedure in a dynamic link library or code resource. Classified under Microsoft Excel Add-in and Automation functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CALL(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CALL: calls a procedure in a dynamic link library or code resource."
      }
    ],
    "keywords": [
      "call",
      "add-in and automation",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/call-function-32d58445-e646-4ffd-8d5e-b45077a5e995"
  },
  {
    "name": "CEILING.MATH",
    "syntax": "CEILING.MATH(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number up, to the nearest integer or to the nearest multiple of significance.",
    "longDescription": "Rounds a number up, to the nearest integer or to the nearest multiple of significance. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CEILING.MATH(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function CEILING.MATH to calculate: rounds a number up, to the nearest integer or to the nearest multiple of significance."
      }
    ],
    "keywords": [
      "ceiling.math",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ceiling-math-function-80f95d2f-b499-4eee-9f16-f795a8e306c8"
  },
  {
    "name": "CEILING.PRECISE",
    "syntax": "CEILING.PRECISE(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number the nearest integer or to the nearest multiple of significance. Regardless of the sign of the number, the number is rounded up..",
    "longDescription": "Rounds a number the nearest integer or to the nearest multiple of significance. Regardless of the sign of the number, the number is rounded up.. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CEILING.PRECISE(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function CEILING.PRECISE to calculate: rounds a number the nearest integer or to the nearest multiple of significance. regardless of the sign of the number, the number is rounded up.."
      }
    ],
    "keywords": [
      "ceiling.precise",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ceiling-precise-function-f366a774-527a-4c92-ba49-af0a196e66cb"
  },
  {
    "name": "CELL",
    "syntax": "CELL(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns information about the formatting, location, or contents of a cell.",
    "longDescription": "Returns information about the formatting, location, or contents of a cell. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CELL(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CELL over the given cell values: returns information about the formatting, location, or contents of a cell."
      }
    ],
    "keywords": [
      "cell",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cell-function-51bd39a5-f338-4dbe-a33f-955d67c2b2cf"
  },
  {
    "name": "CHIDIST",
    "syntax": "CHIDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the one-tailed probability of the chi-squared distribution.",
    "longDescription": "Returns the one-tailed probability of the chi-squared distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHIDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the one-tailed probability of the chi-squared distribution."
      }
    ],
    "keywords": [
      "chidist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chidist-function-c90d0fbc-5b56-4f5f-ab57-34af1bf6897e"
  },
  {
    "name": "CHIINV",
    "syntax": "CHIINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the one-tailed probability of the chi-squared distribution.",
    "longDescription": "Returns the inverse of the one-tailed probability of the chi-squared distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHIINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the one-tailed probability of the chi-squared distribution."
      }
    ],
    "keywords": [
      "chiinv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chiinv-function-cfbea3f6-6e4f-40c9-a87f-20472e0512af"
  },
  {
    "name": "CHITEST",
    "syntax": "CHITEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the test for independence.",
    "longDescription": "Returns the test for independence. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHITEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CHITEST over the given cell values: returns the test for independence."
      }
    ],
    "keywords": [
      "chitest",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chitest-function-981ff871-b694-4134-848e-38ec704577ac"
  },
  {
    "name": "CHISQ.DIST",
    "syntax": "CHISQ.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the cumulative beta probability density function.",
    "longDescription": "Returns the cumulative beta probability density function. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHISQ.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the cumulative beta probability density function."
      }
    ],
    "keywords": [
      "chisq.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chisq-dist-function-8486b05e-5c05-4942-a9ea-f6b341518732"
  },
  {
    "name": "CHISQ.DIST.RT",
    "syntax": "CHISQ.DIST.RT(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the one-tailed probability of the chi-squared distribution.",
    "longDescription": "Returns the one-tailed probability of the chi-squared distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHISQ.DIST.RT(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the one-tailed probability of the chi-squared distribution."
      }
    ],
    "keywords": [
      "chisq.dist.rt",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chisq-dist-rt-function-dc4832e8-ed2b-49ae-8d7c-b28d5804c0f2"
  },
  {
    "name": "CHISQ.INV",
    "syntax": "CHISQ.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the cumulative beta probability density function.",
    "longDescription": "Returns the cumulative beta probability density function. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHISQ.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the cumulative beta probability density function."
      }
    ],
    "keywords": [
      "chisq.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chisq-inv-function-400db556-62b3-472d-80b3-254723e7092f"
  },
  {
    "name": "CHISQ.INV.RT",
    "syntax": "CHISQ.INV.RT(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the one-tailed probability of the chi-squared distribution.",
    "longDescription": "Returns the inverse of the one-tailed probability of the chi-squared distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHISQ.INV.RT(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the one-tailed probability of the chi-squared distribution."
      }
    ],
    "keywords": [
      "chisq.inv.rt",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chisq-inv-rt-function-435b5ed8-98d5-4da6-823f-293e2cbc94fe"
  },
  {
    "name": "CHISQ.TEST",
    "syntax": "CHISQ.TEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the test for independence.",
    "longDescription": "Returns the test for independence. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CHISQ.TEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CHISQ.TEST over the given cell values: returns the test for independence."
      }
    ],
    "keywords": [
      "chisq.test",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/chisq-test-function-2e8a7861-b14a-4985-aa93-fb88de3f260f"
  },
  {
    "name": "COMBIN",
    "syntax": "COMBIN(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the number of combinations for a given number of objects.",
    "longDescription": "Returns the number of combinations for a given number of objects. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COMBIN(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function COMBIN to calculate: returns the number of combinations for a given number of objects."
      }
    ],
    "keywords": [
      "combin",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/combin-function-12a3f276-0a21-423a-8de6-06990aaf638a"
  },
  {
    "name": "COMBINA",
    "syntax": "COMBINA(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "<br aria-hidden=\"true\"> Returns the number of combinations with repetitions for a given number of items.",
    "longDescription": "<br aria-hidden=\"true\"> Returns the number of combinations with repetitions for a given number of items. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COMBINA(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function COMBINA to calculate: <br aria-hidden=\"true\"> returns the number of combinations with repetitions for a given number of items."
      }
    ],
    "keywords": [
      "combina",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/combina-function-efb49eaa-4f4c-4cd2-8179-0ddfcf9d035d"
  },
  {
    "name": "COMPLEX",
    "syntax": "COMPLEX(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Converts real and imaginary coefficients into a complex number.",
    "longDescription": "Converts real and imaginary coefficients into a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COMPLEX(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function COMPLEX over the given cell values: converts real and imaginary coefficients into a complex number."
      }
    ],
    "keywords": [
      "complex",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/complex-function-f0b8f3a9-51cc-4d6d-86fb-3a9362fa4128"
  },
  {
    "name": "CONCATENATE",
    "syntax": "CONCATENATE(text_string, [args])",
    "category": "Text",
    "shortDescription": "Joins several text items into one text item.",
    "longDescription": "Joins several text items into one text item. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CONCATENATE(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function CONCATENATE to the text string: joins several text items into one text item."
      }
    ],
    "keywords": [
      "concatenate",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/concatenate-function-8f8ae884-2ca8-4f7a-b093-75d702bea31d"
  },
  {
    "name": "CONFIDENCE",
    "syntax": "CONFIDENCE(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the confidence interval for a population mean.",
    "longDescription": "Returns the confidence interval for a population mean. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CONFIDENCE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CONFIDENCE over the given cell values: returns the confidence interval for a population mean."
      }
    ],
    "keywords": [
      "confidence",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/confidence-function-75ccc007-f77c-4343-bc14-673642091ad6"
  },
  {
    "name": "CONFIDENCE.NORM",
    "syntax": "CONFIDENCE.NORM(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the confidence interval for a population mean.",
    "longDescription": "Returns the confidence interval for a population mean. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CONFIDENCE.NORM(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CONFIDENCE.NORM over the given cell values: returns the confidence interval for a population mean."
      }
    ],
    "keywords": [
      "confidence.norm",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/confidence-norm-function-7cec58a6-85bb-488d-91c3-63828d4fbfd4"
  },
  {
    "name": "CONFIDENCE.T",
    "syntax": "CONFIDENCE.T(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the confidence interval for a population mean, using a Student's t distribution.",
    "longDescription": "Returns the confidence interval for a population mean, using a Student's t distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CONFIDENCE.T(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CONFIDENCE.T over the given cell values: returns the confidence interval for a population mean, using a student's t distribution."
      }
    ],
    "keywords": [
      "confidence.t",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/confidence-t-function-e8eca395-6c3a-4ba9-9003-79ccc61d3c53"
  },
  {
    "name": "CONVERT",
    "syntax": "CONVERT(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Converts a number from one measurement system to another.",
    "longDescription": "Converts a number from one measurement system to another. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CONVERT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CONVERT over the given cell values: converts a number from one measurement system to another."
      }
    ],
    "keywords": [
      "convert",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/convert-function-d785bef1-808e-4aac-bdcd-666c810f9af2"
  },
  {
    "name": "COPILOT",
    "syntax": "COPILOT(text_string, [args])",
    "category": "Text",
    "shortDescription": "Categorize, summarize, and generate text using Copilot.",
    "longDescription": "Categorize, summarize, and generate text using Copilot. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COPILOT(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function COPILOT to the text string: categorize, summarize, and generate text using copilot."
      }
    ],
    "keywords": [
      "copilot",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/copilot-function-5849821b-755d-4030-a38b-9e20be0cbf62"
  },
  {
    "name": "CORREL",
    "syntax": "CORREL(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the correlation coefficient between two data sets.",
    "longDescription": "Returns the correlation coefficient between two data sets. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CORREL(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CORREL over the given cell values: returns the correlation coefficient between two data sets."
      }
    ],
    "keywords": [
      "correl",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/correl-function-995dcef7-0c0a-4bed-a3fb-239d7b68ca92"
  },
  {
    "name": "COS",
    "syntax": "COS(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the cosine of a number.",
    "longDescription": "Returns the cosine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COS(0.5)",
        "result": "0.8776",
        "explanation": "Calculates the cos value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "cos",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cos-function-0fb808a5-95d6-4553-8148-22aebdce5f05"
  },
  {
    "name": "COSH",
    "syntax": "COSH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic cosine of a number.",
    "longDescription": "Returns the hyperbolic cosine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COSH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the cosh value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "cosh",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cosh-function-e460d426-c471-43e8-9540-a57ff3b70555"
  },
  {
    "name": "COT",
    "syntax": "COT(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic cosine of a number.",
    "longDescription": "Returns the hyperbolic cosine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COT(0.5)",
        "result": "0.5",
        "explanation": "Calculates the cot value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "cot",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cot-function-c446f34d-6fe4-40dc-84f8-cf59e5f5e31a"
  },
  {
    "name": "COTH",
    "syntax": "COTH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the cotangent of an angle.",
    "longDescription": "Returns the cotangent of an angle. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COTH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the coth value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "coth",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/coth-function-2e0b4cb6-0ba0-403e-aed4-deaa71b49df5"
  },
  {
    "name": "COUPDAYBS",
    "syntax": "COUPDAYBS(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the number of days from the beginning of the coupon period to the settlement date.",
    "longDescription": "Returns the number of days from the beginning of the coupon period to the settlement date. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COUPDAYBS(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using COUPDAYBS: returns the number of days from the beginning of the coupon period to the settlement date."
      }
    ],
    "keywords": [
      "coupdaybs",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/coupdaybs-function-eb9a8dfb-2fb2-4c61-8e5d-690b320cf872"
  },
  {
    "name": "COUPDAYS",
    "syntax": "COUPDAYS(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the number of days in the coupon period that contains the settlement date.",
    "longDescription": "Returns the number of days in the coupon period that contains the settlement date. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COUPDAYS(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using COUPDAYS: returns the number of days in the coupon period that contains the settlement date."
      }
    ],
    "keywords": [
      "coupdays",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/coupdays-function-cc64380b-315b-4e7b-950c-b30b0a76f671"
  },
  {
    "name": "COUPDAYSNC",
    "syntax": "COUPDAYSNC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the number of days from the settlement date to the next coupon date.",
    "longDescription": "Returns the number of days from the settlement date to the next coupon date. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COUPDAYSNC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using COUPDAYSNC: returns the number of days from the settlement date to the next coupon date."
      }
    ],
    "keywords": [
      "coupdaysnc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/coupdaysnc-function-5ab3f0b2-029f-4a8b-bb65-47d525eea547"
  },
  {
    "name": "COUPNCD",
    "syntax": "COUPNCD(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the next coupon date after the settlement date.",
    "longDescription": "Returns the next coupon date after the settlement date. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COUPNCD(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using COUPNCD: returns the next coupon date after the settlement date."
      }
    ],
    "keywords": [
      "coupncd",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/coupncd-function-fd962fef-506b-4d9d-8590-16df5393691f"
  },
  {
    "name": "COUPNUM",
    "syntax": "COUPNUM(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the number of coupons payable between the settlement date and maturity date.",
    "longDescription": "Returns the number of coupons payable between the settlement date and maturity date. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COUPNUM(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using COUPNUM: returns the number of coupons payable between the settlement date and maturity date."
      }
    ],
    "keywords": [
      "coupnum",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/coupnum-function-a90af57b-de53-4969-9c99-dd6139db2522"
  },
  {
    "name": "COUPPCD",
    "syntax": "COUPPCD(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the previous coupon date before the settlement date.",
    "longDescription": "Returns the previous coupon date before the settlement date. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COUPPCD(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using COUPPCD: returns the previous coupon date before the settlement date."
      }
    ],
    "keywords": [
      "couppcd",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/couppcd-function-2eb50473-6ee9-4052-a206-77a9a385d5b3"
  },
  {
    "name": "COVAR",
    "syntax": "COVAR(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns covariance, the average of the products of paired deviations.",
    "longDescription": "Returns covariance, the average of the products of paired deviations. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COVAR(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function COVAR over the given cell values: returns covariance, the average of the products of paired deviations."
      }
    ],
    "keywords": [
      "covar",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/covar-function-50479552-2c03-4daf-bd71-a5ab88b2db03"
  },
  {
    "name": "COVARIANCE.P",
    "syntax": "COVARIANCE.P(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns covariance, the average of the products of paired deviations.",
    "longDescription": "Returns covariance, the average of the products of paired deviations. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COVARIANCE.P(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function COVARIANCE.P over the given cell values: returns covariance, the average of the products of paired deviations."
      }
    ],
    "keywords": [
      "covariance.p",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/covariance-p-function-6f0e1e6d-956d-4e4b-9943-cfef0bf9edfc"
  },
  {
    "name": "COVARIANCE.S",
    "syntax": "COVARIANCE.S(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the sample covariance, the average of the products deviations for each data point pair in two data sets.",
    "longDescription": "Returns the sample covariance, the average of the products deviations for each data point pair in two data sets. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=COVARIANCE.S(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function COVARIANCE.S over the given cell values: returns the sample covariance, the average of the products deviations for each data point pair in two data sets."
      }
    ],
    "keywords": [
      "covariance.s",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/covariance-s-function-0a539b74-7371-42aa-a18f-1f5320314977"
  },
  {
    "name": "CRITBINOM",
    "syntax": "CRITBINOM(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value.",
    "longDescription": "Returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CRITBINOM(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function CRITBINOM over the given cell values: returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value."
      }
    ],
    "keywords": [
      "critbinom",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/critbinom-function-eb6b871d-796b-4d21-b69b-e4350d5f407b"
  },
  {
    "name": "CSC",
    "syntax": "CSC(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the cosecant of an angle.",
    "longDescription": "Returns the cosecant of an angle. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CSC(0.5)",
        "result": "0.5",
        "explanation": "Calculates the csc value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "csc",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/csc-function-07379361-219a-4398-8675-07ddc4f135c1"
  },
  {
    "name": "CSCH",
    "syntax": "CSCH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic cosecant of an angle.",
    "longDescription": "Returns the hyperbolic cosecant of an angle. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CSCH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the csch value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "csch",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/csch-function-f58f2c22-eb75-4dd6-84f4-a503527f8eeb"
  },
  {
    "name": "CUBEKPIMEMBER",
    "syntax": "CUBEKPIMEMBER(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a key performance indicator (KPI) name, property, and measure, and displays the name and property in the cell. A KPI is a quantifiable measurement, such as monthly gross profit or quarterly employee turnover, used to monitor an organization's performance..",
    "longDescription": "Returns a key performance indicator (KPI) name, property, and measure, and displays the name and property in the cell. A KPI is a quantifiable measurement, such as monthly gross profit or quarterly employee turnover, used to monitor an organization's performance.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBEKPIMEMBER(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBEKPIMEMBER: returns a key performance indicator (kpi) name, property, and measure, and displays the name and property in the cell. a kpi is a quantifiable measurement, such as monthly gross profit or quarterly employee turnover, used to monitor an organization's performance.."
      }
    ],
    "keywords": [
      "cubekpimember",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cubekpimember-function-744608bf-2c62-42cd-b67a-a56109f4b03b"
  },
  {
    "name": "CUBEMEMBER",
    "syntax": "CUBEMEMBER(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a member or tuple in a cube hierarchy. Use to validate that the member or tuple exists in the cube..",
    "longDescription": "Returns a member or tuple in a cube hierarchy. Use to validate that the member or tuple exists in the cube.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBEMEMBER(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBEMEMBER: returns a member or tuple in a cube hierarchy. use to validate that the member or tuple exists in the cube.."
      }
    ],
    "keywords": [
      "cubemember",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cubemember-function-0f6a15b9-2c18-4819-ae89-e1b5c8b398ad"
  },
  {
    "name": "CUBEMEMBERPROPERTY",
    "syntax": "CUBEMEMBERPROPERTY(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the value of a member property in the cube. Use to validate that a member name exists within the cube and to return the specified property for this member..",
    "longDescription": "Returns the value of a member property in the cube. Use to validate that a member name exists within the cube and to return the specified property for this member.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBEMEMBERPROPERTY(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBEMEMBERPROPERTY: returns the value of a member property in the cube. use to validate that a member name exists within the cube and to return the specified property for this member.."
      }
    ],
    "keywords": [
      "cubememberproperty",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cubememberproperty-function-001e57d6-b35a-49e5-abcd-05ff599e8951"
  },
  {
    "name": "CUBERANKEDMEMBER",
    "syntax": "CUBERANKEDMEMBER(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the nth, or ranked, member in a set. Use to return one or more elements in a set, such as the top sales performer or top 10 students..",
    "longDescription": "Returns the nth, or ranked, member in a set. Use to return one or more elements in a set, such as the top sales performer or top 10 students.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBERANKEDMEMBER(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBERANKEDMEMBER: returns the nth, or ranked, member in a set. use to return one or more elements in a set, such as the top sales performer or top 10 students.."
      }
    ],
    "keywords": [
      "cuberankedmember",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cuberankedmember-function-07efecde-e669-4075-b4bf-6b40df2dc4b3"
  },
  {
    "name": "CUBESET",
    "syntax": "CUBESET(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Defines a calculated set of members or tuples by sending a set expression to the cube on the server, which creates the set, and then returns that set to Microsoft Office Excel..",
    "longDescription": "Defines a calculated set of members or tuples by sending a set expression to the cube on the server, which creates the set, and then returns that set to Microsoft Office Excel.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBESET(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBESET: defines a calculated set of members or tuples by sending a set expression to the cube on the server, which creates the set, and then returns that set to microsoft office excel.."
      }
    ],
    "keywords": [
      "cubeset",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cubeset-function-5b2146bd-62d6-4d04-9d8f-670e993ee1d9"
  },
  {
    "name": "CUBESETCOUNT",
    "syntax": "CUBESETCOUNT(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the number of items in a set..",
    "longDescription": "Returns the number of items in a set.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBESETCOUNT(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBESETCOUNT: returns the number of items in a set.."
      }
    ],
    "keywords": [
      "cubesetcount",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cubesetcount-function-c4c2a438-c1ff-4061-80fe-982f2d705286"
  },
  {
    "name": "CUBEVALUE",
    "syntax": "CUBEVALUE(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns an aggregated value from a cube..",
    "longDescription": "Returns an aggregated value from a cube.. Classified under Microsoft Excel Cube functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUBEVALUE(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using CUBEVALUE: returns an aggregated value from a cube.."
      }
    ],
    "keywords": [
      "cubevalue",
      "cube",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cubevalue-function-8733da24-26d1-4e34-9b3a-84a8f00dcbe0"
  },
  {
    "name": "CUMIPMT",
    "syntax": "CUMIPMT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the cumulative interest paid between two periods.",
    "longDescription": "Returns the cumulative interest paid between two periods. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUMIPMT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using CUMIPMT: returns the cumulative interest paid between two periods."
      }
    ],
    "keywords": [
      "cumipmt",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cumipmt-function-61067bb0-9016-427d-b95b-1a752af0e606"
  },
  {
    "name": "CUMPRINC",
    "syntax": "CUMPRINC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the cumulative principal paid on a loan between two periods.",
    "longDescription": "Returns the cumulative principal paid on a loan between two periods. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=CUMPRINC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using CUMPRINC: returns the cumulative principal paid on a loan between two periods."
      }
    ],
    "keywords": [
      "cumprinc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/cumprinc-function-94a4516d-bd65-41a1-bc16-053a6af4c04d"
  },
  {
    "name": "DATEVALUE",
    "syntax": "DATEVALUE(date_value, [args])",
    "category": "Date & Time",
    "shortDescription": "Converts a date in the form of text to a serial number.",
    "longDescription": "Converts a date in the form of text to a serial number. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DATEVALUE(TODAY())",
        "result": "Value",
        "explanation": "Evaluates date/time operations using DATEVALUE: converts a date in the form of text to a serial number."
      }
    ],
    "keywords": [
      "datevalue",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/datevalue-function-df8b07d4-7761-4a93-bc33-b7471bbff252"
  },
  {
    "name": "DAVERAGE",
    "syntax": "DAVERAGE(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Returns the average of selected database entries.",
    "longDescription": "Returns the average of selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DAVERAGE(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a average calculation."
      }
    ],
    "keywords": [
      "daverage",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/daverage-function-a6a2d5ac-4b4b-48cd-a1d8-7b37834e5aee"
  },
  {
    "name": "DAYS",
    "syntax": "DAYS(end_date, start_date)",
    "category": "Date & Time",
    "shortDescription": "Returns the number of days between two dates.",
    "longDescription": "Returns the number of days between two dates. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DAYS(\"2026-06-15\", \"2026-06-08\")",
        "result": "7",
        "explanation": "Calculates the number of days between June 8, 2026 and June 15, 2026."
      }
    ],
    "keywords": [
      "days",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/days-function-57740535-d549-4395-8728-0f07bff0b9df"
  },
  {
    "name": "DAYS360",
    "syntax": "DAYS360(start_date, end_date, [method])",
    "category": "Date & Time",
    "shortDescription": "Calculates the number of days between two dates based on a 360-day year.",
    "longDescription": "Calculates the number of days between two dates based on a 360-day year. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DAYS360(\"2026-01-01\", \"2026-12-31\")",
        "result": "360",
        "explanation": "Calculates the number of days between two dates based on a 360-day calendar year."
      }
    ],
    "keywords": [
      "days360",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/days360-function-b9a509fd-49ef-407e-94df-0cbda5718c2a"
  },
  {
    "name": "DB",
    "syntax": "DB(cost, salvage, life, period, [month])",
    "category": "Financial",
    "shortDescription": "Returns the depreciation of an asset for a specified period by using the fixed-declining balance method.",
    "longDescription": "Returns the depreciation of an asset for a specified period by using the fixed-declining balance method. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DB(10000, 1000, 5, 1)",
        "result": "3000",
        "explanation": "Calculates the depreciation of an asset using the fixed-declining balance method for period 1."
      }
    ],
    "keywords": [
      "db",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/db-function-354e7d28-5f93-4ff1-8a52-eb4ee549d9d7"
  },
  {
    "name": "DBCS",
    "syntax": "DBCS(text_string, [args])",
    "category": "Text",
    "shortDescription": "Changes half-width (single-byte) English letters or katakana within a character string to full-width (double-byte) characters.",
    "longDescription": "Changes half-width (single-byte) English letters or katakana within a character string to full-width (double-byte) characters. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DBCS(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function DBCS to the text string: changes half-width (single-byte) english letters or katakana within a character string to full-width (double-byte) characters."
      }
    ],
    "keywords": [
      "dbcs",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dbcs-function-a4025e73-63d2-4958-9423-21a24794c9e5"
  },
  {
    "name": "DCOUNT",
    "syntax": "DCOUNT(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Counts the cells that contain numbers in a database.",
    "longDescription": "Counts the cells that contain numbers in a database. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DCOUNT(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a count calculation."
      }
    ],
    "keywords": [
      "dcount",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dcount-function-c1fc7b93-fb0d-4d8d-97db-8d5f076eaeb1"
  },
  {
    "name": "DCOUNTA",
    "syntax": "DCOUNTA(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Counts nonblank cells in a database.",
    "longDescription": "Counts nonblank cells in a database. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DCOUNTA(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a counta calculation."
      }
    ],
    "keywords": [
      "dcounta",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dcounta-function-00232a6d-5a66-4a01-a25b-c1653fda1244"
  },
  {
    "name": "DDB",
    "syntax": "DDB(cost, salvage, life, period, [factor])",
    "category": "Financial",
    "shortDescription": "Returns the depreciation of an asset for a specified period by using the double-declining balance method or some other method that you specify.",
    "longDescription": "Returns the depreciation of an asset for a specified period by using the double-declining balance method or some other method that you specify. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DDB(10000, 1000, 5, 1)",
        "result": "4000",
        "explanation": "Calculates the depreciation of an asset using the double-declining balance method for period 1."
      }
    ],
    "keywords": [
      "ddb",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ddb-function-519a7a37-8772-4c96-85c0-ed2c209717a5"
  },
  {
    "name": "DEC2BIN",
    "syntax": "DEC2BIN(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a decimal number to binary.",
    "longDescription": "Converts a decimal number to binary. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DEC2BIN(10)",
        "result": "\"1010\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in bin."
      }
    ],
    "keywords": [
      "dec2bin",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dec2bin-function-0f63dd0e-5d1a-42d8-b511-5bf5c6d43838"
  },
  {
    "name": "DEC2HEX",
    "syntax": "DEC2HEX(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a decimal number to hexadecimal.",
    "longDescription": "Converts a decimal number to hexadecimal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DEC2HEX(10)",
        "result": "\"A\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in hex."
      }
    ],
    "keywords": [
      "dec2hex",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dec2hex-function-6344ee8b-b6b5-4c6a-a672-f64666704619"
  },
  {
    "name": "DEC2OCT",
    "syntax": "DEC2OCT(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a decimal number to octal.",
    "longDescription": "Converts a decimal number to octal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DEC2OCT(10)",
        "result": "\"12\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in oct."
      }
    ],
    "keywords": [
      "dec2oct",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dec2oct-function-c9d835ca-20b7-40c4-8a9e-d3be351ce00f"
  },
  {
    "name": "DECIMAL",
    "syntax": "DECIMAL(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Converts a text representation of a number in a given base into a decimal number.",
    "longDescription": "Converts a text representation of a number in a given base into a decimal number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DECIMAL(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function DECIMAL to calculate: converts a text representation of a number in a given base into a decimal number."
      }
    ],
    "keywords": [
      "decimal",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/decimal-function-ee554665-6176-46ef-82de-0a283658da2e"
  },
  {
    "name": "DEGREES",
    "syntax": "DEGREES(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Converts radians to degrees.",
    "longDescription": "Converts radians to degrees. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DEGREES(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function DEGREES to calculate: converts radians to degrees."
      }
    ],
    "keywords": [
      "degrees",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/degrees-function-4d6ec4db-e694-4b94-ace0-1cc3f61f9ba1"
  },
  {
    "name": "DELTA",
    "syntax": "DELTA(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Tests whether two values are equal.",
    "longDescription": "Tests whether two values are equal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DELTA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function DELTA over the given cell values: tests whether two values are equal."
      }
    ],
    "keywords": [
      "delta",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/delta-function-2f763672-c959-4e07-ac33-fe03220ba432"
  },
  {
    "name": "DETECTLANGUAGE",
    "syntax": "DETECTLANGUAGE(text_string, [args])",
    "category": "Text",
    "shortDescription": "Identifies the language of a specified text.",
    "longDescription": "Identifies the language of a specified text. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DETECTLANGUAGE(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function DETECTLANGUAGE to the text string: identifies the language of a specified text."
      }
    ],
    "keywords": [
      "detectlanguage",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/detectlanguage-function-0748e285-1912-4d24-b735-57d18142fa3b"
  },
  {
    "name": "DEVSQ",
    "syntax": "DEVSQ(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the sum of squares of deviations.",
    "longDescription": "Returns the sum of squares of deviations. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DEVSQ(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function DEVSQ over the given cell values: returns the sum of squares of deviations."
      }
    ],
    "keywords": [
      "devsq",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/devsq-function-8b739616-8376-4df5-8bd0-cfe0a6caf444"
  },
  {
    "name": "DGET",
    "syntax": "DGET(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Extracts from a database a single record that matches the specified criteria.",
    "longDescription": "Extracts from a database a single record that matches the specified criteria. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DGET(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a get calculation."
      }
    ],
    "keywords": [
      "dget",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dget-function-455568bf-4eef-45f7-90f0-ec250d00892e"
  },
  {
    "name": "DISC",
    "syntax": "DISC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the discount rate for a security.",
    "longDescription": "Returns the discount rate for a security. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DISC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using DISC: returns the discount rate for a security."
      }
    ],
    "keywords": [
      "disc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/disc-function-71fce9f3-3f05-4acf-a5a3-eac6ef4daa53"
  },
  {
    "name": "DMAX",
    "syntax": "DMAX(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Returns the maximum value from selected database entries.",
    "longDescription": "Returns the maximum value from selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DMAX(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a max calculation."
      }
    ],
    "keywords": [
      "dmax",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dmax-function-f4e8209d-8958-4c3d-a1ee-6351665d41c2"
  },
  {
    "name": "DMIN",
    "syntax": "DMIN(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Returns the minimum value from selected database entries.",
    "longDescription": "Returns the minimum value from selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DMIN(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a min calculation."
      }
    ],
    "keywords": [
      "dmin",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dmin-function-4ae6f1d9-1f26-40f1-a783-6dc3680192a3"
  },
  {
    "name": "DOLLAR",
    "syntax": "DOLLAR(text_string, [args])",
    "category": "Text",
    "shortDescription": "Converts a number to text, using the $ (dollar) currency format.",
    "longDescription": "Converts a number to text, using the $ (dollar) currency format. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DOLLAR(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function DOLLAR to the text string: converts a number to text, using the $ (dollar) currency format."
      }
    ],
    "keywords": [
      "dollar",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611"
  },
  {
    "name": "DOLLARDE",
    "syntax": "DOLLARDE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Converts a dollar price, expressed as a fraction, into a dollar price, expressed as a decimal number.",
    "longDescription": "Converts a dollar price, expressed as a fraction, into a dollar price, expressed as a decimal number. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DOLLARDE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using DOLLARDE: converts a dollar price, expressed as a fraction, into a dollar price, expressed as a decimal number."
      }
    ],
    "keywords": [
      "dollarde",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dollarde-function-db85aab0-1677-428a-9dfd-a38476693427"
  },
  {
    "name": "DOLLARFR",
    "syntax": "DOLLARFR(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Converts a dollar price, expressed as a decimal number, into a dollar price, expressed as a fraction.",
    "longDescription": "Converts a dollar price, expressed as a decimal number, into a dollar price, expressed as a fraction. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DOLLARFR(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using DOLLARFR: converts a dollar price, expressed as a decimal number, into a dollar price, expressed as a fraction."
      }
    ],
    "keywords": [
      "dollarfr",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dollarfr-function-0835d163-3023-4a33-9824-3042c5d4f495"
  },
  {
    "name": "DPRODUCT",
    "syntax": "DPRODUCT(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Multiplies the values in a particular field of records that match the criteria in a database.",
    "longDescription": "Multiplies the values in a particular field of records that match the criteria in a database. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DPRODUCT(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a product calculation."
      }
    ],
    "keywords": [
      "dproduct",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dproduct-function-4f96b13e-d49c-47a7-b769-22f6d017cb31"
  },
  {
    "name": "DROP",
    "syntax": "DROP(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Excludes a specified number of rows or columns from the start or end of an array.",
    "longDescription": "Excludes a specified number of rows or columns from the start or end of an array. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DROP(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using DROP: excludes a specified number of rows or columns from the start or end of an array."
      }
    ],
    "keywords": [
      "drop",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/drop-function-1cb4e151-9e17-4838-abe5-9ba48d8c6a34"
  },
  {
    "name": "DSTDEV",
    "syntax": "DSTDEV(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Estimates the standard deviation based on a sample of selected database entries.",
    "longDescription": "Estimates the standard deviation based on a sample of selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DSTDEV(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a stdev calculation."
      }
    ],
    "keywords": [
      "dstdev",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dstdev-function-026b8c73-616d-4b5e-b072-241871c4ab96"
  },
  {
    "name": "DSTDEVP",
    "syntax": "DSTDEVP(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Calculates the standard deviation based on the entire population of selected database entries.",
    "longDescription": "Calculates the standard deviation based on the entire population of selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DSTDEVP(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a stdevp calculation."
      }
    ],
    "keywords": [
      "dstdevp",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dstdevp-function-04b78995-da03-4813-bbd9-d74fd0f5d94b"
  },
  {
    "name": "DSUM",
    "syntax": "DSUM(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Adds the numbers in the field column of records in the database that match the criteria.",
    "longDescription": "Adds the numbers in the field column of records in the database that match the criteria. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DSUM(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a sum calculation."
      }
    ],
    "keywords": [
      "dsum",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dsum-function-53181285-0c4b-4f5a-aaa3-529a322be41b"
  },
  {
    "name": "DURATION",
    "syntax": "DURATION(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the annual duration of a security with periodic interest payments.",
    "longDescription": "Returns the annual duration of a security with periodic interest payments. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DURATION(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using DURATION: returns the annual duration of a security with periodic interest payments."
      }
    ],
    "keywords": [
      "duration",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/duration-function-b254ea57-eadc-4602-a86a-c8e369334038"
  },
  {
    "name": "DVAR",
    "syntax": "DVAR(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Estimates variance based on a sample from selected database entries.",
    "longDescription": "Estimates variance based on a sample from selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DVAR(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a var calculation."
      }
    ],
    "keywords": [
      "dvar",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dvar-function-d6747ca9-99c7-48bb-996e-9d7af00f3ed1"
  },
  {
    "name": "DVARP",
    "syntax": "DVARP(database, field, criteria)",
    "category": "Information",
    "shortDescription": "Calculates variance based on the entire population of selected database entries.",
    "longDescription": "Calculates variance based on the entire population of selected database entries. Classified under Microsoft Excel Database functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=DVARP(A1:C10, \"Sales\", E1:F2)",
        "result": "4500",
        "explanation": "Applies the database operation to extract rows from A1:C10 that match the criteria in E1:F2, then performs a varp calculation."
      }
    ],
    "keywords": [
      "dvarp",
      "database",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/dvarp-function-eb0ba387-9cb7-45c8-81e9-0394912502fc"
  },
  {
    "name": "EFFECT",
    "syntax": "EFFECT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the effective annual interest rate.",
    "longDescription": "Returns the effective annual interest rate. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EFFECT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using EFFECT: returns the effective annual interest rate."
      }
    ],
    "keywords": [
      "effect",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/effect-function-910d4e4c-79e2-4009-95e6-507e04f11bc4"
  },
  {
    "name": "ENCODEURL",
    "syntax": "ENCODEURL(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns a URL-encoded string.",
    "longDescription": "Returns a URL-encoded string. Classified under Microsoft Excel Web functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ENCODEURL(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ENCODEURL over the given cell values: returns a url-encoded string."
      }
    ],
    "keywords": [
      "encodeurl",
      "web",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/encodeurl-function-07c7fb90-7c60-4bff-8687-fac50fe33d0e"
  },
  {
    "name": "ERF",
    "syntax": "ERF(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the error function.",
    "longDescription": "Returns the error function. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ERF(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ERF over the given cell values: returns the error function."
      }
    ],
    "keywords": [
      "erf",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/erf-function-c53c7e7b-5482-4b6c-883e-56df3c9af349"
  },
  {
    "name": "ERF.PRECISE",
    "syntax": "ERF.PRECISE(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the error function.",
    "longDescription": "Returns the error function. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ERF.PRECISE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ERF.PRECISE over the given cell values: returns the error function."
      }
    ],
    "keywords": [
      "erf.precise",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/erf-precise-function-9a349593-705c-4278-9a98-e4122831a8e0"
  },
  {
    "name": "ERFC",
    "syntax": "ERFC(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the complementary error function.",
    "longDescription": "Returns the complementary error function. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ERFC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ERFC over the given cell values: returns the complementary error function."
      }
    ],
    "keywords": [
      "erfc",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/erfc-function-736e0318-70ba-4e8b-8d08-461fe68b71b3"
  },
  {
    "name": "ERFC.PRECISE",
    "syntax": "ERFC.PRECISE(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the complementary ERF function integrated between x and infinity.",
    "longDescription": "Returns the complementary ERF function integrated between x and infinity. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ERFC.PRECISE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ERFC.PRECISE over the given cell values: returns the complementary erf function integrated between x and infinity."
      }
    ],
    "keywords": [
      "erfc.precise",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/erfc-precise-function-e90e6bab-f45e-45df-b2ac-cd2eb4d4a273"
  },
  {
    "name": "ERROR.TYPE",
    "syntax": "ERROR.TYPE(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns a number corresponding to an error type.",
    "longDescription": "Returns a number corresponding to an error type. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ERROR.TYPE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ERROR.TYPE over the given cell values: returns a number corresponding to an error type."
      }
    ],
    "keywords": [
      "error.type",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/error-type-function-10958677-7c8d-44f7-ae77-b9a9ee6eefaa"
  },
  {
    "name": "EUROCONVERT",
    "syntax": "EUROCONVERT(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Converts a number to euros, converts a number from euros to a euro member currency, or converts a number from one euro member currency to another by using the euro as an intermediary (triangulation)..",
    "longDescription": "Converts a number to euros, converts a number from euros to a euro member currency, or converts a number from one euro member currency to another by using the euro as an intermediary (triangulation).. Classified under Microsoft Excel Add-in and Automation functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EUROCONVERT(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using EUROCONVERT: converts a number to euros, converts a number from euros to a euro member currency, or converts a number from one euro member currency to another by using the euro as an intermediary (triangulation).."
      }
    ],
    "keywords": [
      "euroconvert",
      "add-in and automation",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/euroconvert-function-79c8fd67-c665-450c-bb6c-15fc92f8345c"
  },
  {
    "name": "EVEN",
    "syntax": "EVEN(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number up to the nearest even integer.",
    "longDescription": "Rounds a number up to the nearest even integer. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EVEN(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function EVEN to calculate: rounds a number up to the nearest even integer."
      }
    ],
    "keywords": [
      "even",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/even-function-197b5f06-c795-4c1e-8696-3c3b8a646cf9"
  },
  {
    "name": "EXP",
    "syntax": "EXP(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns <i class=\"ocpItalic\">e</i> raised to the power of a given number.",
    "longDescription": "Returns <i class=\"ocpItalic\">e</i> raised to the power of a given number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EXP(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function EXP to calculate: returns <i class=\"ocpitalic\">e</i> raised to the power of a given number."
      }
    ],
    "keywords": [
      "exp",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/exp-function-c578f034-2c45-4c37-bc8c-329660a63abe"
  },
  {
    "name": "EXPAND",
    "syntax": "EXPAND(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Expands or pads an array to specified row and column dimensions.",
    "longDescription": "Expands or pads an array to specified row and column dimensions. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EXPAND(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using EXPAND: expands or pads an array to specified row and column dimensions."
      }
    ],
    "keywords": [
      "expand",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/expand-function-7433fba5-4ad1-41da-a904-d5d95808bc38"
  },
  {
    "name": "EXPON.DIST",
    "syntax": "EXPON.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the exponential distribution.",
    "longDescription": "Returns the exponential distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EXPON.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the exponential distribution."
      }
    ],
    "keywords": [
      "expon.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/expon-dist-function-4c12ae24-e563-4155-bf3e-8b78b6ae140e"
  },
  {
    "name": "EXPONDIST",
    "syntax": "EXPONDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the exponential distribution.",
    "longDescription": "Returns the exponential distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=EXPONDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the exponential distribution."
      }
    ],
    "keywords": [
      "expondist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/expondist-function-68ab45fd-cd6d-4887-9770-9357eb8ee06a"
  },
  {
    "name": "FACT",
    "syntax": "FACT(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the factorial of a number.",
    "longDescription": "Returns the factorial of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FACT(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function FACT to calculate: returns the factorial of a number."
      }
    ],
    "keywords": [
      "fact",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/fact-function-ca8588c2-15f2-41c0-8e8c-c11bd471a4f3"
  },
  {
    "name": "FACTDOUBLE",
    "syntax": "FACTDOUBLE(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the double factorial of a number.",
    "longDescription": "Returns the double factorial of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FACTDOUBLE(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function FACTDOUBLE to calculate: returns the double factorial of a number."
      }
    ],
    "keywords": [
      "factdouble",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/factdouble-function-e67697ac-d214-48eb-b7b7-cce2589ecac8"
  },
  {
    "name": "F.DIST",
    "syntax": "F.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the F probability distribution.",
    "longDescription": "Returns the F probability distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=F.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the f probability distribution."
      }
    ],
    "keywords": [
      "f.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/f-dist-function-a887efdc-7c8e-46cb-a74a-f884cd29b25d"
  },
  {
    "name": "FDIST",
    "syntax": "FDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the F probability distribution.",
    "longDescription": "Returns the F probability distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the f probability distribution."
      }
    ],
    "keywords": [
      "fdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/fdist-function-ecf76fba-b3f1-4e7d-a57e-6a5b7460b786"
  },
  {
    "name": "F.DIST.RT",
    "syntax": "F.DIST.RT(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the F probability distribution.",
    "longDescription": "Returns the F probability distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=F.DIST.RT(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the f probability distribution."
      }
    ],
    "keywords": [
      "f.dist.rt",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/f-dist-rt-function-d74cbb00-6017-4ac9-b7d7-6049badc0520"
  },
  {
    "name": "FILTERXML",
    "syntax": "FILTERXML(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns specific data from the XML content by using the specified XPath.",
    "longDescription": "Returns specific data from the XML content by using the specified XPath. Classified under Microsoft Excel Web functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FILTERXML(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FILTERXML over the given cell values: returns specific data from the xml content by using the specified xpath."
      }
    ],
    "keywords": [
      "filterxml",
      "web",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/filterxml-function-4df72efc-11ec-4951-86f5-c1374812f5b7"
  },
  {
    "name": "FINDFINDB",
    "syntax": "FINDFINDB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Finds one text value within another (case-sensitive).",
    "longDescription": "Finds one text value within another (case-sensitive). Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FINDFINDB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function FINDFINDB to the text string: finds one text value within another (case-sensitive)."
      }
    ],
    "keywords": [
      "findfindb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/find-function-c7912941-af2a-4bdf-a553-d0d89b0a0628"
  },
  {
    "name": "F.INV",
    "syntax": "F.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the F probability distribution.",
    "longDescription": "Returns the inverse of the F probability distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=F.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the f probability distribution."
      }
    ],
    "keywords": [
      "f.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/f-inv-function-0dda0cf9-4ea0-42fd-8c3c-417a1ff30dbe"
  },
  {
    "name": "F.INV.RT",
    "syntax": "F.INV.RT(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the F probability distribution.",
    "longDescription": "Returns the inverse of the F probability distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=F.INV.RT(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the f probability distribution."
      }
    ],
    "keywords": [
      "f.inv.rt",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/f-inv-rt-function-d371aa8f-b0b1-40ef-9cc2-496f0693ac00"
  },
  {
    "name": "FINV",
    "syntax": "FINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the F probability distribution.",
    "longDescription": "Returns the inverse of the F probability distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the f probability distribution."
      }
    ],
    "keywords": [
      "finv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/finv-function-4d46c97c-c368-4852-bc15-41e8e31140b1"
  },
  {
    "name": "FISHER",
    "syntax": "FISHER(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the Fisher transformation.",
    "longDescription": "Returns the Fisher transformation. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FISHER(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FISHER over the given cell values: returns the fisher transformation."
      }
    ],
    "keywords": [
      "fisher",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/fisher-function-d656523c-5076-4f95-b87b-7741bf236c69"
  },
  {
    "name": "FISHERINV",
    "syntax": "FISHERINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the Fisher transformation.",
    "longDescription": "Returns the inverse of the Fisher transformation. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FISHERINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the fisher transformation."
      }
    ],
    "keywords": [
      "fisherinv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/fisherinv-function-62504b39-415a-4284-a285-19c8e82f86bb"
  },
  {
    "name": "FIXED",
    "syntax": "FIXED(text_string, [args])",
    "category": "Text",
    "shortDescription": "Formats a number as text with a fixed number of decimals.",
    "longDescription": "Formats a number as text with a fixed number of decimals. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FIXED(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function FIXED to the text string: formats a number as text with a fixed number of decimals."
      }
    ],
    "keywords": [
      "fixed",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a"
  },
  {
    "name": "FLOOR.MATH",
    "syntax": "FLOOR.MATH(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number down, to the nearest integer or to the nearest multiple of significance.",
    "longDescription": "Rounds a number down, to the nearest integer or to the nearest multiple of significance. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FLOOR.MATH(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function FLOOR.MATH to calculate: rounds a number down, to the nearest integer or to the nearest multiple of significance."
      }
    ],
    "keywords": [
      "floor.math",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/floor-math-function-c302b599-fbdb-4177-ba19-2c2b1249a2f5"
  },
  {
    "name": "FLOOR.PRECISE",
    "syntax": "FLOOR.PRECISE(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number the nearest integer or to the nearest multiple of significance. Regardless of the sign of the number, the number is rounded up..",
    "longDescription": "Rounds a number the nearest integer or to the nearest multiple of significance. Regardless of the sign of the number, the number is rounded up.. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FLOOR.PRECISE(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function FLOOR.PRECISE to calculate: rounds a number the nearest integer or to the nearest multiple of significance. regardless of the sign of the number, the number is rounded up.."
      }
    ],
    "keywords": [
      "floor.precise",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/floor-precise-function-f769b468-1452-4617-8dc3-02f842a0702e"
  },
  {
    "name": "FORECAST",
    "syntax": "FORECAST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a value along a linear trend.",
    "longDescription": "Returns a value along a linear trend. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FORECAST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FORECAST over the given cell values: returns a value along a linear trend."
      }
    ],
    "keywords": [
      "forecast",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99"
  },
  {
    "name": "FORECAST.ETS",
    "syntax": "FORECAST.ETS(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a future value based on existing (historical) values by using the AAA version of the Exponential Smoothing (ETS) algorithm.",
    "longDescription": "Returns a future value based on existing (historical) values by using the AAA version of the Exponential Smoothing (ETS) algorithm. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FORECAST.ETS(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FORECAST.ETS over the given cell values: returns a future value based on existing (historical) values by using the aaa version of the exponential smoothing (ets) algorithm."
      }
    ],
    "keywords": [
      "forecast.ets",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/forecasting-functions-reference-897a2fe9-6595-4680-a0b0-93e0308d5f6e#_FORECAST.ETS"
  },
  {
    "name": "FORECAST.ETS.CONFINT",
    "syntax": "FORECAST.ETS.CONFINT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a confidence interval for the forecast value at the specified target date.",
    "longDescription": "Returns a confidence interval for the forecast value at the specified target date. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FORECAST.ETS.CONFINT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FORECAST.ETS.CONFINT over the given cell values: returns a confidence interval for the forecast value at the specified target date."
      }
    ],
    "keywords": [
      "forecast.ets.confint",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/forecasting-functions-reference-897a2fe9-6595-4680-a0b0-93e0308d5f6e#_FORECAST.ETS.CONFINT"
  },
  {
    "name": "FORECAST.ETS.SEASONALITY",
    "syntax": "FORECAST.ETS.SEASONALITY(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the length of the repetitive pattern Excel detects for the specified time series.",
    "longDescription": "Returns the length of the repetitive pattern Excel detects for the specified time series. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FORECAST.ETS.SEASONALITY(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FORECAST.ETS.SEASONALITY over the given cell values: returns the length of the repetitive pattern excel detects for the specified time series."
      }
    ],
    "keywords": [
      "forecast.ets.seasonality",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/forecasting-functions-reference-897a2fe9-6595-4680-a0b0-93e0308d5f6e#_FORECAST.ETS.SEASONALITY"
  },
  {
    "name": "FORECAST.ETS.STAT",
    "syntax": "FORECAST.ETS.STAT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a statistical value as a result of time series forecasting.",
    "longDescription": "Returns a statistical value as a result of time series forecasting. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FORECAST.ETS.STAT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FORECAST.ETS.STAT over the given cell values: returns a statistical value as a result of time series forecasting."
      }
    ],
    "keywords": [
      "forecast.ets.stat",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/forecasting-functions-reference-897a2fe9-6595-4680-a0b0-93e0308d5f6e#_FORECAST.ETS.STAT"
  },
  {
    "name": "FORECAST.LINEAR",
    "syntax": "FORECAST.LINEAR(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a future value based on existing values.",
    "longDescription": "Returns a future value based on existing values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FORECAST.LINEAR(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FORECAST.LINEAR over the given cell values: returns a future value based on existing values."
      }
    ],
    "keywords": [
      "forecast.linear",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/forecasting-functions-reference-897a2fe9-6595-4680-a0b0-93e0308d5f6e#_FORECAST.LINEAR"
  },
  {
    "name": "FREQUENCY",
    "syntax": "FREQUENCY(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a frequency distribution as a vertical array.",
    "longDescription": "Returns a frequency distribution as a vertical array. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FREQUENCY(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FREQUENCY over the given cell values: returns a frequency distribution as a vertical array."
      }
    ],
    "keywords": [
      "frequency",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/frequency-function-44e3be2b-eca0-42cd-a3f7-fd9ea898fdb9"
  },
  {
    "name": "F.TEST",
    "syntax": "F.TEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the result of an F-test.",
    "longDescription": "Returns the result of an F-test. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=F.TEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function F.TEST over the given cell values: returns the result of an f-test."
      }
    ],
    "keywords": [
      "f.test",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/f-test-function-100a59e7-4108-46f8-8443-78ffacb6c0a7"
  },
  {
    "name": "FTEST",
    "syntax": "FTEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the result of an F-test.",
    "longDescription": "Returns the result of an F-test. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FTEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function FTEST over the given cell values: returns the result of an f-test."
      }
    ],
    "keywords": [
      "ftest",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ftest-function-4c9e1202-53fe-428c-a737-976f6fc3f9fd"
  },
  {
    "name": "FVSCHEDULE",
    "syntax": "FVSCHEDULE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the future value of an initial principal after applying a series of compound interest rates.",
    "longDescription": "Returns the future value of an initial principal after applying a series of compound interest rates. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=FVSCHEDULE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using FVSCHEDULE: returns the future value of an initial principal after applying a series of compound interest rates."
      }
    ],
    "keywords": [
      "fvschedule",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/fvschedule-function-bec29522-bd87-4082-bab9-a241f3fb251d"
  },
  {
    "name": "GAMMA",
    "syntax": "GAMMA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the Gamma function value.",
    "longDescription": "Returns the Gamma function value. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GAMMA over the given cell values: returns the gamma function value."
      }
    ],
    "keywords": [
      "gamma",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gamma-function-ce1702b1-cf55-471d-8307-f83be0fc5297"
  },
  {
    "name": "GAMMA.DIST",
    "syntax": "GAMMA.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the gamma distribution.",
    "longDescription": "Returns the gamma distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMA.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the gamma distribution."
      }
    ],
    "keywords": [
      "gamma.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gamma-dist-function-9b6f1538-d11c-4d5f-8966-21f6a2201def"
  },
  {
    "name": "GAMMADIST",
    "syntax": "GAMMADIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the gamma distribution.",
    "longDescription": "Returns the gamma distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMADIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the gamma distribution."
      }
    ],
    "keywords": [
      "gammadist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gammadist-function-7327c94d-0f05-4511-83df-1dd7ed23e19e"
  },
  {
    "name": "GAMMA.INV",
    "syntax": "GAMMA.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the gamma cumulative distribution.",
    "longDescription": "Returns the inverse of the gamma cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMA.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the gamma cumulative distribution."
      }
    ],
    "keywords": [
      "gamma.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gamma-inv-function-74991443-c2b0-4be5-aaab-1aa4d71fbb18"
  },
  {
    "name": "GAMMAINV",
    "syntax": "GAMMAINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the gamma cumulative distribution.",
    "longDescription": "Returns the inverse of the gamma cumulative distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMAINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the gamma cumulative distribution."
      }
    ],
    "keywords": [
      "gammainv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gammainv-function-06393558-37ab-47d0-aa63-432f99e7916d"
  },
  {
    "name": "GAMMALN",
    "syntax": "GAMMALN(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the natural logarithm of the gamma function, Γ(x).",
    "longDescription": "Returns the natural logarithm of the gamma function, Γ(x). Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMALN(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GAMMALN over the given cell values: returns the natural logarithm of the gamma function, γ(x)."
      }
    ],
    "keywords": [
      "gammaln",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gammaln-function-b838c48b-c65f-484f-9e1d-141c55470eb9"
  },
  {
    "name": "GAMMALN.PRECISE",
    "syntax": "GAMMALN.PRECISE(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the natural logarithm of the gamma function, Γ(x).",
    "longDescription": "Returns the natural logarithm of the gamma function, Γ(x). Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAMMALN.PRECISE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GAMMALN.PRECISE over the given cell values: returns the natural logarithm of the gamma function, γ(x)."
      }
    ],
    "keywords": [
      "gammaln.precise",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gammaln-precise-function-5cdfe601-4e1e-4189-9d74-241ef1caa599"
  },
  {
    "name": "GAUSS",
    "syntax": "GAUSS(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns 0.5 less than the standard normal cumulative distribution.",
    "longDescription": "Returns 0.5 less than the standard normal cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GAUSS(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GAUSS over the given cell values: returns 0.5 less than the standard normal cumulative distribution."
      }
    ],
    "keywords": [
      "gauss",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gauss-function-069f1b4e-7dee-4d6a-a71f-4b69044a6b33"
  },
  {
    "name": "GCD",
    "syntax": "GCD(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the greatest common divisor.",
    "longDescription": "Returns the greatest common divisor. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GCD(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function GCD to calculate: returns the greatest common divisor."
      }
    ],
    "keywords": [
      "gcd",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gcd-function-d5107a51-69e3-461f-8e4c-ddfc21b5073a"
  },
  {
    "name": "GEOMEAN",
    "syntax": "GEOMEAN(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the geometric mean.",
    "longDescription": "Returns the geometric mean. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GEOMEAN(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GEOMEAN over the given cell values: returns the geometric mean."
      }
    ],
    "keywords": [
      "geomean",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/geomean-function-db1ac48d-25a5-40a0-ab83-0b38980e40d5"
  },
  {
    "name": "GESTEP",
    "syntax": "GESTEP(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Tests whether a number is greater than a threshold value.",
    "longDescription": "Tests whether a number is greater than a threshold value. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GESTEP(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GESTEP over the given cell values: tests whether a number is greater than a threshold value."
      }
    ],
    "keywords": [
      "gestep",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/gestep-function-f37e7d2a-41da-4129-be95-640883fca9df"
  },
  {
    "name": "GETPIVOTDATA",
    "syntax": "GETPIVOTDATA(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns data stored in a PivotTable report.",
    "longDescription": "Returns data stored in a PivotTable report. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GETPIVOTDATA(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using GETPIVOTDATA: returns data stored in a pivottable report."
      }
    ],
    "keywords": [
      "getpivotdata",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/getpivotdata-function-8c083b99-a922-4ca0-af5e-3af55960761f"
  },
  {
    "name": "GROUPBY",
    "syntax": "GROUPBY(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Helps a user group, aggregate, sort, and filter data based on the fields you specify.",
    "longDescription": "Helps a user group, aggregate, sort, and filter data based on the fields you specify. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GROUPBY(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using GROUPBY: helps a user group, aggregate, sort, and filter data based on the fields you specify."
      }
    ],
    "keywords": [
      "groupby",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/groupby-function-5e08ae8c-6800-4b72-b623-c41773611505"
  },
  {
    "name": "GROWTH",
    "syntax": "GROWTH(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns values along an exponential trend.",
    "longDescription": "Returns values along an exponential trend. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=GROWTH(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function GROWTH over the given cell values: returns values along an exponential trend."
      }
    ],
    "keywords": [
      "growth",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/growth-function-541a91dc-3d5e-437d-b156-21324e68b80d"
  },
  {
    "name": "HARMEAN",
    "syntax": "HARMEAN(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the harmonic mean.",
    "longDescription": "Returns the harmonic mean. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HARMEAN(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function HARMEAN over the given cell values: returns the harmonic mean."
      }
    ],
    "keywords": [
      "harmean",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/harmean-function-5efd9184-fab5-42f9-b1d3-57883a1d3bc6"
  },
  {
    "name": "HEX2BIN",
    "syntax": "HEX2BIN(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a hexadecimal number to binary.",
    "longDescription": "Converts a hexadecimal number to binary. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HEX2BIN(10)",
        "result": "\"1010\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in bin."
      }
    ],
    "keywords": [
      "hex2bin",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/hex2bin-function-a13aafaa-5737-4920-8424-643e581828c1"
  },
  {
    "name": "HEX2DEC",
    "syntax": "HEX2DEC(number)",
    "category": "Information",
    "shortDescription": "Converts a hexadecimal number to decimal.",
    "longDescription": "Converts a hexadecimal number to decimal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HEX2DEC(\"A\")",
        "result": "10",
        "explanation": "Converts the hex representation of \"A\" to its decimal equivalent (10)."
      }
    ],
    "keywords": [
      "hex2dec",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/hex2dec-function-8c8c3155-9f37-45a5-a3ee-ee5379ef106e"
  },
  {
    "name": "HEX2OCT",
    "syntax": "HEX2OCT(number, [places])",
    "category": "Information",
    "shortDescription": "Converts a hexadecimal number to octal.",
    "longDescription": "Converts a hexadecimal number to octal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HEX2OCT(10)",
        "result": "\"12\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in oct."
      }
    ],
    "keywords": [
      "hex2oct",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/hex2oct-function-54d52808-5d19-4bd0-8a63-1096a5d11912"
  },
  {
    "name": "HOUR",
    "syntax": "HOUR(serial_number)",
    "category": "Date & Time",
    "shortDescription": "Converts a serial number to an hour.",
    "longDescription": "Converts a serial number to an hour. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HOUR(\"15:30:00\")",
        "result": "15",
        "explanation": "Extracts the hour component (15) from the time string."
      }
    ],
    "keywords": [
      "hour",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/hour-function-a3afa879-86cb-4339-b1b5-2dd2d7310ac7"
  },
  {
    "name": "HYPGEOM.DIST",
    "syntax": "HYPGEOM.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the hypergeometric distribution.",
    "longDescription": "Returns the hypergeometric distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HYPGEOM.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the hypergeometric distribution."
      }
    ],
    "keywords": [
      "hypgeom.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/hypgeom-dist-function-6dbd547f-1d12-4b1f-8ae5-b0d9e3d22fbf"
  },
  {
    "name": "HYPGEOMDIST",
    "syntax": "HYPGEOMDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the hypergeometric distribution.",
    "longDescription": "Returns the hypergeometric distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=HYPGEOMDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the hypergeometric distribution."
      }
    ],
    "keywords": [
      "hypgeomdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/hypgeomdist-function-23e37961-2871-4195-9629-d0b2c108a12e"
  },
  {
    "name": "IMABS",
    "syntax": "IMABS(inumber)",
    "category": "Information",
    "shortDescription": "Returns the absolute value (modulus) of a complex number.",
    "longDescription": "Returns the absolute value (modulus) of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMABS(\"3+4i\")",
        "result": "5",
        "explanation": "Calculates the absolute value (modulus) of the complex number 3+4i."
      }
    ],
    "keywords": [
      "imabs",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imabs-function-b31e73c6-d90c-4062-90bc-8eb351d765a1"
  },
  {
    "name": "IMAGE",
    "syntax": "IMAGE(inumber)",
    "category": "Lookup & Reference",
    "shortDescription": "Returns an image from a given source.",
    "longDescription": "Returns an image from a given source. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMAGE(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns an image from a given source for the complex number 1+i."
      }
    ],
    "keywords": [
      "image",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/image-function-7e112975-5e52-4f2a-b9da-1d913d51f5d5"
  },
  {
    "name": "IMAGINARY",
    "syntax": "IMAGINARY(inumber)",
    "category": "Information",
    "shortDescription": "Returns the imaginary coefficient of a complex number.",
    "longDescription": "Returns the imaginary coefficient of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMAGINARY(\"3+4i\")",
        "result": "4",
        "explanation": "Returns the imaginary coefficient of the complex number 3+4i."
      }
    ],
    "keywords": [
      "imaginary",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imaginary-function-dd5952fd-473d-44d9-95a1-9a17b23e428a"
  },
  {
    "name": "IMARGUMENT",
    "syntax": "IMARGUMENT(inumber)",
    "category": "Information",
    "shortDescription": "Returns the argument theta, an angle expressed in radians.",
    "longDescription": "Returns the argument theta, an angle expressed in radians. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMARGUMENT(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the argument theta, an angle expressed in radians for the complex number 1+i."
      }
    ],
    "keywords": [
      "imargument",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imargument-function-eed37ec1-23b3-4f59-b9f3-d340358a034a"
  },
  {
    "name": "IMCONJUGATE",
    "syntax": "IMCONJUGATE(inumber)",
    "category": "Information",
    "shortDescription": "Returns the complex conjugate of a complex number.",
    "longDescription": "Returns the complex conjugate of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMCONJUGATE(\"3+4i\")",
        "result": "\"3-4i\"",
        "explanation": "Returns the complex conjugate of the complex number 3+4i."
      }
    ],
    "keywords": [
      "imconjugate",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imconjugate-function-2e2fc1ea-f32b-4f9b-9de6-233853bafd42"
  },
  {
    "name": "IMCOS",
    "syntax": "IMCOS(inumber)",
    "category": "Information",
    "shortDescription": "Returns the cosine of a complex number.",
    "longDescription": "Returns the cosine of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMCOS(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the cosine of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imcos",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imcos-function-dad75277-f592-4a6b-ad6c-be93a808a53c"
  },
  {
    "name": "IMCOSH",
    "syntax": "IMCOSH(inumber)",
    "category": "Information",
    "shortDescription": "Returns the hyperbolic cosine of a complex number.",
    "longDescription": "Returns the hyperbolic cosine of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMCOSH(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the hyperbolic cosine of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imcosh",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imcosh-function-053e4ddb-4122-458b-be9a-457c405e90ff"
  },
  {
    "name": "IMCOT",
    "syntax": "IMCOT(inumber)",
    "category": "Information",
    "shortDescription": "Returns the cotangent of a complex number.",
    "longDescription": "Returns the cotangent of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMCOT(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the cotangent of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imcot",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imcot-function-dc6a3607-d26a-4d06-8b41-8931da36442c"
  },
  {
    "name": "IMCSC",
    "syntax": "IMCSC(inumber)",
    "category": "Information",
    "shortDescription": "Returns the cosecant of a complex number.",
    "longDescription": "Returns the cosecant of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMCSC(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the cosecant of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imcsc",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imcsc-function-9e158d8f-2ddf-46cd-9b1d-98e29904a323"
  },
  {
    "name": "IMCSCH",
    "syntax": "IMCSCH(inumber)",
    "category": "Information",
    "shortDescription": "Returns the hyperbolic cosecant of a complex number.",
    "longDescription": "Returns the hyperbolic cosecant of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMCSCH(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the hyperbolic cosecant of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imcsch",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imcsch-function-c0ae4f54-5f09-4fef-8da0-dc33ea2c5ca9"
  },
  {
    "name": "IMDIV",
    "syntax": "IMDIV(inumber1, inumber2)",
    "category": "Information",
    "shortDescription": "Returns the quotient of two complex numbers.",
    "longDescription": "Returns the quotient of two complex numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMDIV(\"1+2i\", \"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Divides the complex number 1+2i by 1+i."
      }
    ],
    "keywords": [
      "imdiv",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imdiv-function-a505aff7-af8a-4451-8142-77ec3d74d83f"
  },
  {
    "name": "IMEXP",
    "syntax": "IMEXP(inumber)",
    "category": "Information",
    "shortDescription": "Returns the exponential of a complex number.",
    "longDescription": "Returns the exponential of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMEXP(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the exponential of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imexp",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imexp-function-c6f8da1f-e024-4c0c-b802-a60e7147a95f"
  },
  {
    "name": "IMLN",
    "syntax": "IMLN(inumber)",
    "category": "Information",
    "shortDescription": "Returns the natural logarithm of a complex number.",
    "longDescription": "Returns the natural logarithm of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMLN(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the natural logarithm of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imln",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imln-function-32b98bcf-8b81-437c-a636-6fb3aad509d8"
  },
  {
    "name": "IMLOG10",
    "syntax": "IMLOG10(inumber)",
    "category": "Information",
    "shortDescription": "Returns the base-10 logarithm of a complex number.",
    "longDescription": "Returns the base-10 logarithm of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMLOG10(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the base-10 logarithm of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imlog10",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imlog10-function-58200fca-e2a2-4271-8a98-ccd4360213a5"
  },
  {
    "name": "IMLOG2",
    "syntax": "IMLOG2(inumber)",
    "category": "Information",
    "shortDescription": "Returns the base-2 logarithm of a complex number.",
    "longDescription": "Returns the base-2 logarithm of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMLOG2(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the base-2 logarithm of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imlog2",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imlog2-function-152e13b4-bc79-486c-a243-e6a676878c51"
  },
  {
    "name": "IMPOWER",
    "syntax": "IMPOWER(inumber, number)",
    "category": "Information",
    "shortDescription": "Returns a complex number raised to an integer power.",
    "longDescription": "Returns a complex number raised to an integer power. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMPOWER(\"1+i\", 2)",
        "result": "\"2i\"",
        "explanation": "Raises the complex number 1+i to the power of 2."
      }
    ],
    "keywords": [
      "impower",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/impower-function-210fd2f5-f8ff-4c6a-9d60-30e34fbdef39"
  },
  {
    "name": "IMPRODUCT",
    "syntax": "IMPRODUCT(inumber1, [inumber2], ...)",
    "category": "Information",
    "shortDescription": "Returns the product of complex numbers.",
    "longDescription": "Returns the product of complex numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMPRODUCT(\"3+4i\", \"2i\")",
        "result": "\"-8+6i\"",
        "explanation": "Multiplies complex numbers: (3+4i) * 2i = 6i - 8 = -8+6i."
      }
    ],
    "keywords": [
      "improduct",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/improduct-function-2fb8651a-a4f2-444f-975e-8ba7aab3a5ba"
  },
  {
    "name": "IMREAL",
    "syntax": "IMREAL(inumber)",
    "category": "Information",
    "shortDescription": "Returns the real coefficient of a complex number.",
    "longDescription": "Returns the real coefficient of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMREAL(\"3+4i\")",
        "result": "3",
        "explanation": "Returns the real coefficient of the complex number 3+4i."
      }
    ],
    "keywords": [
      "imreal",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imreal-function-d12bc4c0-25d0-4bb3-a25f-ece1938bf366"
  },
  {
    "name": "IMSEC",
    "syntax": "IMSEC(inumber)",
    "category": "Information",
    "shortDescription": "Returns the secant of a complex number.",
    "longDescription": "Returns the secant of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSEC(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the secant of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imsec",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsec-function-6df11132-4411-4df4-a3dc-1f17372459e0"
  },
  {
    "name": "IMSECH",
    "syntax": "IMSECH(inumber)",
    "category": "Information",
    "shortDescription": "Returns the hyperbolic secant of a complex number.",
    "longDescription": "Returns the hyperbolic secant of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSECH(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the hyperbolic secant of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imsech",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsech-function-f250304f-788b-4505-954e-eb01fa50903b"
  },
  {
    "name": "IMSIN",
    "syntax": "IMSIN(inumber)",
    "category": "Information",
    "shortDescription": "Returns the sine of a complex number.",
    "longDescription": "Returns the sine of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSIN(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the sine of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imsin",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsin-function-1ab02a39-a721-48de-82ef-f52bf37859f6"
  },
  {
    "name": "IMSINH",
    "syntax": "IMSINH(inumber)",
    "category": "Information",
    "shortDescription": "Returns the hyperbolic sine of a complex number.",
    "longDescription": "Returns the hyperbolic sine of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSINH(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the hyperbolic sine of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imsinh",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsinh-function-dfb9ec9e-8783-4985-8c42-b028e9e8da3d"
  },
  {
    "name": "IMSQRT",
    "syntax": "IMSQRT(inumber)",
    "category": "Information",
    "shortDescription": "Returns the square root of a complex number.",
    "longDescription": "Returns the square root of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSQRT(\"-4\")",
        "result": "\"2i\"",
        "explanation": "Calculates the square root of the complex number -4."
      }
    ],
    "keywords": [
      "imsqrt",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsqrt-function-e1753f80-ba11-4664-a10e-e17368396b70"
  },
  {
    "name": "IMSUB",
    "syntax": "IMSUB(inumber1, inumber2)",
    "category": "Information",
    "shortDescription": "Returns the difference between two complex numbers.",
    "longDescription": "Returns the difference between two complex numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSUB(\"3+4i\", \"1+2i\")",
        "result": "\"2+2i\"",
        "explanation": "Subtracts the second complex number from the first: (3-1) + (4-2)i = 2+2i."
      }
    ],
    "keywords": [
      "imsub",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsub-function-2e404b4d-4935-4e85-9f52-cb08b9a45054"
  },
  {
    "name": "IMSUM",
    "syntax": "IMSUM(inumber1, [inumber2], ...)",
    "category": "Information",
    "shortDescription": "Returns the sum of complex numbers.",
    "longDescription": "Returns the sum of complex numbers. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMSUM(\"3+4i\", \"1+2i\")",
        "result": "\"4+6i\"",
        "explanation": "Adds two complex numbers: (3+1) + (4+2)i = 4+6i."
      }
    ],
    "keywords": [
      "imsum",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imsum-function-81542999-5f1c-4da6-9ffe-f1d7aaa9457f"
  },
  {
    "name": "IMTAN",
    "syntax": "IMTAN(inumber)",
    "category": "Information",
    "shortDescription": "Returns the tangent of a complex number.",
    "longDescription": "Returns the tangent of a complex number. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IMTAN(\"1+i\")",
        "result": "\"1.5+0.5i\"",
        "explanation": "Calculates the returns the tangent of a complex number for the complex number 1+i."
      }
    ],
    "keywords": [
      "imtan",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/imtan-function-8478f45d-610a-43cf-8544-9fc0b553a132"
  },
  {
    "name": "INFO",
    "syntax": "INFO(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns information about the current operating environment.",
    "longDescription": "Returns information about the current operating environment. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=INFO(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function INFO over the given cell values: returns information about the current operating environment."
      }
    ],
    "keywords": [
      "info",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/info-function-725f259a-0e4b-49b3-8b52-58815c69acae"
  },
  {
    "name": "INTERCEPT",
    "syntax": "INTERCEPT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the intercept of the linear regression line.",
    "longDescription": "Returns the intercept of the linear regression line. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=INTERCEPT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function INTERCEPT over the given cell values: returns the intercept of the linear regression line."
      }
    ],
    "keywords": [
      "intercept",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/intercept-function-2a9b74e2-9d47-4772-b663-3bca70bf63ef"
  },
  {
    "name": "INTRATE",
    "syntax": "INTRATE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the interest rate for a fully invested security.",
    "longDescription": "Returns the interest rate for a fully invested security. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=INTRATE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using INTRATE: returns the interest rate for a fully invested security."
      }
    ],
    "keywords": [
      "intrate",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/intrate-function-5cb34dde-a221-4cb6-b3eb-0b9e55e1316f"
  },
  {
    "name": "IPMT",
    "syntax": "IPMT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the interest payment for an investment for a given period.",
    "longDescription": "Returns the interest payment for an investment for a given period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=IPMT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using IPMT: returns the interest payment for an investment for a given period."
      }
    ],
    "keywords": [
      "ipmt",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ipmt-function-5cce0ad6-8402-4a41-8d29-61a0b054cb6f"
  },
  {
    "name": "ISERR",
    "syntax": "ISERR(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value is any error value except #N/A.",
    "longDescription": "Returns TRUE if the value is any error value except #N/A. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISERR(A1)",
        "result": "TRUE",
        "explanation": "Evaluates if A1 satisfies the condition: returns true if the value is any error value except #n/a."
      }
    ],
    "keywords": [
      "iserr",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISEVEN",
    "syntax": "ISEVEN(number)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the number is even.",
    "longDescription": "Returns TRUE if the number is even. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISEVEN(3)",
        "result": "FALSE",
        "explanation": "Returns FALSE since 3 is not an even number."
      }
    ],
    "keywords": [
      "iseven",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/iseven-function-aa15929a-d77b-4fbb-92f4-2f479af55356"
  },
  {
    "name": "ISFORMULA",
    "syntax": "ISFORMULA(reference)",
    "category": "Information",
    "shortDescription": "Returns TRUE if there is a reference to a cell that contains a formula.",
    "longDescription": "Returns TRUE if there is a reference to a cell that contains a formula. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISFORMULA(A1)",
        "result": "TRUE",
        "explanation": "Returns TRUE if cell A1 contains a formula."
      }
    ],
    "keywords": [
      "isformula",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/isformula-function-e4d1355f-7121-4ef2-801e-3839bfd6b1e5"
  },
  {
    "name": "ISODD",
    "syntax": "ISODD(number)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the number is odd.",
    "longDescription": "Returns TRUE if the number is odd. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISODD(3)",
        "result": "TRUE",
        "explanation": "Returns TRUE since 3 is an odd number."
      }
    ],
    "keywords": [
      "isodd",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISOMITTED",
    "syntax": "ISOMITTED(value)",
    "category": "Information",
    "shortDescription": "Checks whether the value in a LAMBDA is missing and returns TRUE or FALSE.",
    "longDescription": "Checks whether the value in a LAMBDA is missing and returns TRUE or FALSE. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISOMITTED(A1)",
        "result": "TRUE",
        "explanation": "Evaluates if A1 satisfies the condition: checks whether the value in a lambda is missing and returns true or false."
      }
    ],
    "keywords": [
      "isomitted",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/isomitted-function-831d6fbc-0f07-40c4-9c5b-9c73fd1d60c1"
  },
  {
    "name": "ISREF",
    "syntax": "ISREF(value)",
    "category": "Information",
    "shortDescription": "Returns TRUE if the value is a reference.",
    "longDescription": "Returns TRUE if the value is a reference. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISREF(A1:B2)",
        "result": "TRUE",
        "explanation": "Returns TRUE since A1:B2 is a valid cell range reference."
      }
    ],
    "keywords": [
      "isref",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665"
  },
  {
    "name": "ISO.CEILING",
    "syntax": "ISO.CEILING(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns a number that is rounded up to the nearest integer or to the nearest multiple of significance.",
    "longDescription": "Returns a number that is rounded up to the nearest integer or to the nearest multiple of significance. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISO.CEILING(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function ISO.CEILING to calculate: returns a number that is rounded up to the nearest integer or to the nearest multiple of significance."
      }
    ],
    "keywords": [
      "iso.ceiling",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/iso-ceiling-function-e587bb73-6cc2-4113-b664-ff5b09859a83"
  },
  {
    "name": "ISOWEEKNUM",
    "syntax": "ISOWEEKNUM(date)",
    "category": "Date & Time",
    "shortDescription": "Returns the number of the ISO week number of the year for a given date.",
    "longDescription": "Returns the number of the ISO week number of the year for a given date. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISOWEEKNUM(\"2026-06-08\")",
        "result": "24",
        "explanation": "Calculates the ISO week number of the year for June 8, 2026."
      }
    ],
    "keywords": [
      "isoweeknum",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/isoweeknum-function-1c2d0afe-d25b-4ab1-8894-8d0520e90e0e"
  },
  {
    "name": "ISPMT",
    "syntax": "ISPMT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Calculates the interest paid during a specific period of an investment.",
    "longDescription": "Calculates the interest paid during a specific period of an investment. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ISPMT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ISPMT: calculates the interest paid during a specific period of an investment."
      }
    ],
    "keywords": [
      "ispmt",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ispmt-function-fa58adb6-9d39-4ce0-8f43-75399cea56cc"
  },
  {
    "name": "JIS",
    "syntax": "JIS(text_string, [args])",
    "category": "Text",
    "shortDescription": "Changes half-width (single-byte) characters within a string to full-width (double-byte) characters.",
    "longDescription": "Changes half-width (single-byte) characters within a string to full-width (double-byte) characters. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=JIS(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function JIS to the text string: changes half-width (single-byte) characters within a string to full-width (double-byte) characters."
      }
    ],
    "keywords": [
      "jis",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/jis-function-b72fb1a7-ba52-448a-b7d3-d2610868b7e2"
  },
  {
    "name": "KURT",
    "syntax": "KURT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the kurtosis of a data set.",
    "longDescription": "Returns the kurtosis of a data set. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=KURT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function KURT over the given cell values: returns the kurtosis of a data set."
      }
    ],
    "keywords": [
      "kurt",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/kurt-function-bc3a265c-5da4-4dcb-b7fd-c237789095ab"
  },
  {
    "name": "LCM",
    "syntax": "LCM(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the least common multiple.",
    "longDescription": "Returns the least common multiple. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LCM(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function LCM to calculate: returns the least common multiple."
      }
    ],
    "keywords": [
      "lcm",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/lcm-function-7152b67a-8bb5-4075-ae5c-06ede5563c94"
  },
  {
    "name": "LEFTLEFTB",
    "syntax": "LEFTLEFTB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Returns the leftmost characters from a text value.",
    "longDescription": "Returns the leftmost characters from a text value. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LEFTLEFTB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function LEFTLEFTB to the text string: returns the leftmost characters from a text value."
      }
    ],
    "keywords": [
      "leftleftb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/left-function-9203d2d2-7960-479b-84c6-1ea52b99640c"
  },
  {
    "name": "LENLENB",
    "syntax": "LENLENB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Returns the number of characters in a text string.",
    "longDescription": "Returns the number of characters in a text string. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LENLENB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function LENLENB to the text string: returns the number of characters in a text string."
      }
    ],
    "keywords": [
      "lenlenb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/len-function-29236f94-cedc-429d-affd-b5e33d2c67cb"
  },
  {
    "name": "LINEST",
    "syntax": "LINEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the parameters of a linear trend.",
    "longDescription": "Returns the parameters of a linear trend. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LINEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function LINEST over the given cell values: returns the parameters of a linear trend."
      }
    ],
    "keywords": [
      "linest",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/linest-function-84d7d0d9-6e50-4101-977a-fa7abf772b6d"
  },
  {
    "name": "LN",
    "syntax": "LN(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the natural logarithm of a number.",
    "longDescription": "Returns the natural logarithm of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LN(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function LN to calculate: returns the natural logarithm of a number."
      }
    ],
    "keywords": [
      "ln",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ln-function-81fe1ed7-dac9-4acd-ba1d-07a142c6118f"
  },
  {
    "name": "LOG",
    "syntax": "LOG(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the logarithm of a number to a specified base.",
    "longDescription": "Returns the logarithm of a number to a specified base. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOG(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function LOG to calculate: returns the logarithm of a number to a specified base."
      }
    ],
    "keywords": [
      "log",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/log-function-4e82f196-1ca9-4747-8fb0-6c4a3abb3280"
  },
  {
    "name": "LOG10",
    "syntax": "LOG10(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the base-10 logarithm of a number.",
    "longDescription": "Returns the base-10 logarithm of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOG10(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function LOG10 to calculate: returns the base-10 logarithm of a number."
      }
    ],
    "keywords": [
      "log10",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/log10-function-c75b881b-49dd-44fb-b6f4-37e3486a0211"
  },
  {
    "name": "LOGEST",
    "syntax": "LOGEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the parameters of an exponential trend.",
    "longDescription": "Returns the parameters of an exponential trend. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOGEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function LOGEST over the given cell values: returns the parameters of an exponential trend."
      }
    ],
    "keywords": [
      "logest",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/logest-function-f27462d8-3657-4030-866b-a272c1d18b4b"
  },
  {
    "name": "LOGINV",
    "syntax": "LOGINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the lognormal cumulative distribution.",
    "longDescription": "Returns the inverse of the lognormal cumulative distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOGINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the lognormal cumulative distribution."
      }
    ],
    "keywords": [
      "loginv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/loginv-function-0bd7631a-2725-482b-afb4-de23df77acfe"
  },
  {
    "name": "LOGNORM.DIST",
    "syntax": "LOGNORM.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the cumulative lognormal distribution.",
    "longDescription": "Returns the cumulative lognormal distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOGNORM.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the cumulative lognormal distribution."
      }
    ],
    "keywords": [
      "lognorm.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/lognorm-dist-function-eb60d00b-48a9-4217-be2b-6074aee6b070"
  },
  {
    "name": "LOGNORMDIST",
    "syntax": "LOGNORMDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the cumulative lognormal distribution.",
    "longDescription": "Returns the cumulative lognormal distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOGNORMDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the cumulative lognormal distribution."
      }
    ],
    "keywords": [
      "lognormdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/lognormdist-function-f8d194cb-9ee3-4034-8c75-1bdb3884100b"
  },
  {
    "name": "LOGNORM.INV",
    "syntax": "LOGNORM.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the lognormal cumulative distribution.",
    "longDescription": "Returns the inverse of the lognormal cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOGNORM.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the lognormal cumulative distribution."
      }
    ],
    "keywords": [
      "lognorm.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/lognorm-inv-function-fe79751a-f1f2-4af8-a0a1-e151b2d4f600"
  },
  {
    "name": "LOOKUP",
    "syntax": "LOOKUP(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Looks up values in a vector or array.",
    "longDescription": "Looks up values in a vector or array. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=LOOKUP(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using LOOKUP: looks up values in a vector or array."
      }
    ],
    "keywords": [
      "lookup",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/lookup-function-446d94af-663b-451d-8251-369d5e3864cb"
  },
  {
    "name": "MAKEARRAY",
    "syntax": "MAKEARRAY(value1, [value2], ...)",
    "category": "Logical",
    "shortDescription": "Returns a calculated array of a specified row and column size, by applying a LAMBDA.",
    "longDescription": "Returns a calculated array of a specified row and column size, by applying a LAMBDA. Classified under Microsoft Excel Logical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MAKEARRAY(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MAKEARRAY over the given cell values: returns a calculated array of a specified row and column size, by applying a lambda."
      }
    ],
    "keywords": [
      "makearray",
      "logical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/makearray-function-b80da5ad-b338-4149-a523-5b221da09097"
  },
  {
    "name": "MAP",
    "syntax": "MAP(value1, [value2], ...)",
    "category": "Logical",
    "shortDescription": "Returns an array formed by mapping each value in the array(s) to a new value by applying a LAMBDA to create a new value.",
    "longDescription": "Returns an array formed by mapping each value in the array(s) to a new value by applying a LAMBDA to create a new value. Classified under Microsoft Excel Logical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MAP(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MAP over the given cell values: returns an array formed by mapping each value in the array(s) to a new value by applying a lambda to create a new value."
      }
    ],
    "keywords": [
      "map",
      "logical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/map-function-48006093-f97c-47c1-bfcc-749263bb1f01"
  },
  {
    "name": "MAXA",
    "syntax": "MAXA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the maximum value in a list of arguments, including numbers, text, and logical values.",
    "longDescription": "Returns the maximum value in a list of arguments, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MAXA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MAXA over the given cell values: returns the maximum value in a list of arguments, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "maxa",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/maxa-function-814bda1e-3840-4bff-9365-2f59ac2ee62d"
  },
  {
    "name": "MAXIFS",
    "syntax": "MAXIFS(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the maximum value among cells specified by a given set of conditions or criteria.",
    "longDescription": "Returns the maximum value among cells specified by a given set of conditions or criteria. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MAXIFS(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MAXIFS over the given cell values: returns the maximum value among cells specified by a given set of conditions or criteria."
      }
    ],
    "keywords": [
      "maxifs",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883"
  },
  {
    "name": "MDETERM",
    "syntax": "MDETERM(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the matrix determinant of an array.",
    "longDescription": "Returns the matrix determinant of an array. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MDETERM(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function MDETERM to calculate: returns the matrix determinant of an array."
      }
    ],
    "keywords": [
      "mdeterm",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mdeterm-function-e7bfa857-3834-422b-b871-0ffd03717020"
  },
  {
    "name": "MDURATION",
    "syntax": "MDURATION(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the Macauley modified duration for a security with an assumed par value of $100.",
    "longDescription": "Returns the Macauley modified duration for a security with an assumed par value of $100. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MDURATION(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using MDURATION: returns the macauley modified duration for a security with an assumed par value of $100."
      }
    ],
    "keywords": [
      "mduration",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mduration-function-b3786a69-4f20-469a-94ad-33e5b90a763c"
  },
  {
    "name": "MIDMIDB",
    "syntax": "MIDMIDB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Returns a specific number of characters from a text string starting at the position you specify.",
    "longDescription": "Returns a specific number of characters from a text string starting at the position you specify. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MIDMIDB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function MIDMIDB to the text string: returns a specific number of characters from a text string starting at the position you specify."
      }
    ],
    "keywords": [
      "midmidb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mid-function-d5f9e25c-d7d6-472e-b568-4ecb12433028"
  },
  {
    "name": "MINIFS",
    "syntax": "MINIFS(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the minimum value among cells specified by a given set of conditions or criteria..",
    "longDescription": "Returns the minimum value among cells specified by a given set of conditions or criteria.. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MINIFS(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MINIFS over the given cell values: returns the minimum value among cells specified by a given set of conditions or criteria.."
      }
    ],
    "keywords": [
      "minifs",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599"
  },
  {
    "name": "MINA",
    "syntax": "MINA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the smallest value in a list of arguments, including numbers, text, and logical values.",
    "longDescription": "Returns the smallest value in a list of arguments, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MINA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MINA over the given cell values: returns the smallest value in a list of arguments, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "mina",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mina-function-245a6f46-7ca5-4dc7-ab49-805341bc31d3"
  },
  {
    "name": "MINUTE",
    "syntax": "MINUTE(serial_number)",
    "category": "Date & Time",
    "shortDescription": "Converts a serial number to a minute.",
    "longDescription": "Converts a serial number to a minute. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MINUTE(\"15:30:00\")",
        "result": "30",
        "explanation": "Extracts the minute component (30) from the time string."
      }
    ],
    "keywords": [
      "minute",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/minute-function-af728df0-05c4-4b07-9eed-a84801a60589"
  },
  {
    "name": "MINVERSE",
    "syntax": "MINVERSE(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the matrix inverse of an array.",
    "longDescription": "Returns the matrix inverse of an array. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MINVERSE(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function MINVERSE to calculate: returns the matrix inverse of an array."
      }
    ],
    "keywords": [
      "minverse",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/minverse-function-11f55086-adde-4c9f-8eb9-59da2d72efc6"
  },
  {
    "name": "MIRR",
    "syntax": "MIRR(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the internal rate of return where positive and negative cash flows are financed at different rates.",
    "longDescription": "Returns the internal rate of return where positive and negative cash flows are financed at different rates. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MIRR(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using MIRR: returns the internal rate of return where positive and negative cash flows are financed at different rates."
      }
    ],
    "keywords": [
      "mirr",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mirr-function-b020f038-7492-4fb4-93c1-35c345b53524"
  },
  {
    "name": "MMULT",
    "syntax": "MMULT(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the matrix product of two arrays.",
    "longDescription": "Returns the matrix product of two arrays. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MMULT(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function MMULT to calculate: returns the matrix product of two arrays."
      }
    ],
    "keywords": [
      "mmult",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mmult-function-40593ed7-a3cd-4b6b-b9a3-e4ad3c7245eb"
  },
  {
    "name": "MODE.MULT",
    "syntax": "MODE.MULT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a vertical array of the most frequently occurring, or repetitive values in an array or range of data.",
    "longDescription": "Returns a vertical array of the most frequently occurring, or repetitive values in an array or range of data. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MODE.MULT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MODE.MULT over the given cell values: returns a vertical array of the most frequently occurring, or repetitive values in an array or range of data."
      }
    ],
    "keywords": [
      "mode.mult",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mode-mult-function-50fd9464-b2ba-4191-b57a-39446689ae8c"
  },
  {
    "name": "MODE.SNGL",
    "syntax": "MODE.SNGL(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the most common value in a data set.",
    "longDescription": "Returns the most common value in a data set. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MODE.SNGL(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function MODE.SNGL over the given cell values: returns the most common value in a data set."
      }
    ],
    "keywords": [
      "mode.sngl",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/mode-sngl-function-f1267c16-66c6-4386-959f-8fba5f8bb7f8"
  },
  {
    "name": "MULTINOMIAL",
    "syntax": "MULTINOMIAL(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the multinomial of a set of numbers.",
    "longDescription": "Returns the multinomial of a set of numbers. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MULTINOMIAL(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function MULTINOMIAL to calculate: returns the multinomial of a set of numbers."
      }
    ],
    "keywords": [
      "multinomial",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/multinomial-function-6fa6373c-6533-41a2-a45e-a56db1db1bf6"
  },
  {
    "name": "MUNIT",
    "syntax": "MUNIT(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the unit matrix or the specified dimension.",
    "longDescription": "Returns the unit matrix or the specified dimension. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=MUNIT(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function MUNIT to calculate: returns the unit matrix or the specified dimension."
      }
    ],
    "keywords": [
      "munit",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/munit-function-c9fe916a-dc26-4105-997d-ba22799853a3"
  },
  {
    "name": "NA",
    "syntax": "NA(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the error value #N/A.",
    "longDescription": "Returns the error value #N/A. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function NA over the given cell values: returns the error value #n/a."
      }
    ],
    "keywords": [
      "na",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/na-function-5469c2d1-a90c-4fb5-9bbc-64bd9bb6b47c"
  },
  {
    "name": "NEGBINOM.DIST",
    "syntax": "NEGBINOM.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the negative binomial distribution.",
    "longDescription": "Returns the negative binomial distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NEGBINOM.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the negative binomial distribution."
      }
    ],
    "keywords": [
      "negbinom.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/negbinom-dist-function-c8239f89-c2d0-45bd-b6af-172e570f8599"
  },
  {
    "name": "NEGBINOMDIST",
    "syntax": "NEGBINOMDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the negative binomial distribution.",
    "longDescription": "Returns the negative binomial distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NEGBINOMDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the negative binomial distribution."
      }
    ],
    "keywords": [
      "negbinomdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/negbinomdist-function-f59b0a37-bae2-408d-b115-a315609ba714"
  },
  {
    "name": "NETWORKDAYS.INTL",
    "syntax": "NETWORKDAYS.INTL(date_value, [args])",
    "category": "Date & Time",
    "shortDescription": "Returns the number of whole workdays between two dates using parameters to indicate which and how many days are weekend days.",
    "longDescription": "Returns the number of whole workdays between two dates using parameters to indicate which and how many days are weekend days. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NETWORKDAYS.INTL(TODAY())",
        "result": "Value",
        "explanation": "Evaluates date/time operations using NETWORKDAYS.INTL: returns the number of whole workdays between two dates using parameters to indicate which and how many days are weekend days."
      }
    ],
    "keywords": [
      "networkdays.intl",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/networkdays-intl-function-a9b26239-4f20-46a1-9ab8-4e925bfd5e28"
  },
  {
    "name": "NOMINAL",
    "syntax": "NOMINAL(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the annual nominal interest rate.",
    "longDescription": "Returns the annual nominal interest rate. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NOMINAL(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using NOMINAL: returns the annual nominal interest rate."
      }
    ],
    "keywords": [
      "nominal",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/nominal-function-7f1ae29b-6b92-435e-b950-ad8b190ddd2b"
  },
  {
    "name": "NORM.DIST",
    "syntax": "NORM.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the normal cumulative distribution.",
    "longDescription": "Returns the normal cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORM.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the normal cumulative distribution."
      }
    ],
    "keywords": [
      "norm.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/norm-dist-function-edb1cc14-a21c-4e53-839d-8082074c9f8d"
  },
  {
    "name": "NORMDIST",
    "syntax": "NORMDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the normal cumulative distribution.",
    "longDescription": "Returns the normal cumulative distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORMDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the normal cumulative distribution."
      }
    ],
    "keywords": [
      "normdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/normdist-function-126db625-c53e-4591-9a22-c9ff422d6d58"
  },
  {
    "name": "NORMINV",
    "syntax": "NORMINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the normal cumulative distribution.",
    "longDescription": "Returns the inverse of the normal cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORMINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the normal cumulative distribution."
      }
    ],
    "keywords": [
      "norminv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/norminv-function-87981ab8-2de0-4cb0-b1aa-e21d4cb879b8"
  },
  {
    "name": "NORM.INV",
    "syntax": "NORM.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the normal cumulative distribution.",
    "longDescription": "Returns the inverse of the normal cumulative distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORM.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the normal cumulative distribution."
      }
    ],
    "keywords": [
      "norm.inv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/norm-inv-function-54b30935-fee7-493c-bedb-2278a9db7e13"
  },
  {
    "name": "NORM.S.DIST",
    "syntax": "NORM.S.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the standard normal cumulative distribution.",
    "longDescription": "Returns the standard normal cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORM.S.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the standard normal cumulative distribution."
      }
    ],
    "keywords": [
      "norm.s.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/norm-s-dist-function-1e787282-3832-4520-a9ae-bd2a8d99ba88"
  },
  {
    "name": "NORMSDIST",
    "syntax": "NORMSDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the standard normal cumulative distribution.",
    "longDescription": "Returns the standard normal cumulative distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORMSDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the standard normal cumulative distribution."
      }
    ],
    "keywords": [
      "normsdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/normsdist-function-463369ea-0345-445d-802a-4ff0d6ce7cac"
  },
  {
    "name": "NORM.S.INV",
    "syntax": "NORM.S.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the standard normal cumulative distribution.",
    "longDescription": "Returns the inverse of the standard normal cumulative distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORM.S.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the standard normal cumulative distribution."
      }
    ],
    "keywords": [
      "norm.s.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/norm-s-inv-function-d6d556b4-ab7f-49cd-b526-5a20918452b1"
  },
  {
    "name": "NORMSINV",
    "syntax": "NORMSINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the standard normal cumulative distribution.",
    "longDescription": "Returns the inverse of the standard normal cumulative distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NORMSINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the standard normal cumulative distribution."
      }
    ],
    "keywords": [
      "normsinv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/normsinv-function-8d1bce66-8e4d-4f3b-967c-30eed61f019d"
  },
  {
    "name": "NUMBERVALUE",
    "syntax": "NUMBERVALUE(text_string, [args])",
    "category": "Text",
    "shortDescription": "Converts text to number in a locale-independent manner.",
    "longDescription": "Converts text to number in a locale-independent manner. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=NUMBERVALUE(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function NUMBERVALUE to the text string: converts text to number in a locale-independent manner."
      }
    ],
    "keywords": [
      "numbervalue",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/numbervalue-function-1b05c8cf-2bfa-4437-af70-596c7ea7d879"
  },
  {
    "name": "OCT2BIN",
    "syntax": "OCT2BIN(number, [places])",
    "category": "Information",
    "shortDescription": "Converts an octal number to binary.",
    "longDescription": "Converts an octal number to binary. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=OCT2BIN(10)",
        "result": "\"1010\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in bin."
      }
    ],
    "keywords": [
      "oct2bin",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oct2bin-function-55383471-3c56-4d27-9522-1a8ec646c589"
  },
  {
    "name": "OCT2DEC",
    "syntax": "OCT2DEC(number)",
    "category": "Information",
    "shortDescription": "Converts an octal number to decimal.",
    "longDescription": "Converts an octal number to decimal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=OCT2DEC(12)",
        "result": "10",
        "explanation": "Converts the oct representation of 12 to its decimal equivalent (10)."
      }
    ],
    "keywords": [
      "oct2dec",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oct2dec-function-87606014-cb98-44b2-8dbb-e48f8ced1554"
  },
  {
    "name": "OCT2HEX",
    "syntax": "OCT2HEX(number, [places])",
    "category": "Information",
    "shortDescription": "Converts an octal number to hexadecimal.",
    "longDescription": "Converts an octal number to hexadecimal. Classified under Microsoft Excel Engineering functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=OCT2HEX(10)",
        "result": "\"A\"",
        "explanation": "Converts the decimal value 10 to its equivalent representation in hex."
      }
    ],
    "keywords": [
      "oct2hex",
      "engineering",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oct2hex-function-912175b4-d497-41b4-a029-221f051b858f"
  },
  {
    "name": "ODD",
    "syntax": "ODD(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Rounds a number up to the nearest odd integer.",
    "longDescription": "Rounds a number up to the nearest odd integer. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ODD(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function ODD to calculate: rounds a number up to the nearest odd integer."
      }
    ],
    "keywords": [
      "odd",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/odd-function-deae64eb-e08a-4c88-8b40-6d0b42575c98"
  },
  {
    "name": "ODDFPRICE",
    "syntax": "ODDFPRICE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the price per $100 face value of a security with an odd first period.",
    "longDescription": "Returns the price per $100 face value of a security with an odd first period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ODDFPRICE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ODDFPRICE: returns the price per $100 face value of a security with an odd first period."
      }
    ],
    "keywords": [
      "oddfprice",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oddfprice-function-d7d664a8-34df-4233-8d2b-922bcf6a69e1"
  },
  {
    "name": "ODDFYIELD",
    "syntax": "ODDFYIELD(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the yield of a security with an odd first period.",
    "longDescription": "Returns the yield of a security with an odd first period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ODDFYIELD(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ODDFYIELD: returns the yield of a security with an odd first period."
      }
    ],
    "keywords": [
      "oddfyield",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oddfyield-function-66bc8b7b-6501-4c93-9ce3-2fd16220fe37"
  },
  {
    "name": "ODDLPRICE",
    "syntax": "ODDLPRICE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the price per $100 face value of a security with an odd last period.",
    "longDescription": "Returns the price per $100 face value of a security with an odd last period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ODDLPRICE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ODDLPRICE: returns the price per $100 face value of a security with an odd last period."
      }
    ],
    "keywords": [
      "oddlprice",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oddlprice-function-fb657749-d200-4902-afaf-ed5445027fc4"
  },
  {
    "name": "ODDLYIELD",
    "syntax": "ODDLYIELD(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the yield of a security with an odd last period.",
    "longDescription": "Returns the yield of a security with an odd last period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ODDLYIELD(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using ODDLYIELD: returns the yield of a security with an odd last period."
      }
    ],
    "keywords": [
      "oddlyield",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/oddlyield-function-c873d088-cf40-435f-8d41-c8232fee9238"
  },
  {
    "name": "PDURATION",
    "syntax": "PDURATION(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the number of periods required by an investment to reach a specified value.",
    "longDescription": "Returns the number of periods required by an investment to reach a specified value. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PDURATION(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using PDURATION: returns the number of periods required by an investment to reach a specified value."
      }
    ],
    "keywords": [
      "pduration",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/pduration-function-44f33460-5be5-4c90-b857-22308892adaf"
  },
  {
    "name": "PEARSON",
    "syntax": "PEARSON(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the Pearson product moment correlation coefficient.",
    "longDescription": "Returns the Pearson product moment correlation coefficient. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PEARSON(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PEARSON over the given cell values: returns the pearson product moment correlation coefficient."
      }
    ],
    "keywords": [
      "pearson",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/pearson-function-0c3e30fc-e5af-49c4-808a-3ef66e034c18"
  },
  {
    "name": "PERCENTILE.EXC",
    "syntax": "PERCENTILE.EXC(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the k-th percentile of values in a range, where k is in the range 0..1, exclusive.",
    "longDescription": "Returns the k-th percentile of values in a range, where k is in the range 0..1, exclusive. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTILE.EXC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERCENTILE.EXC over the given cell values: returns the k-th percentile of values in a range, where k is in the range 0..1, exclusive."
      }
    ],
    "keywords": [
      "percentile.exc",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentile-exc-function-bbaa7204-e9e1-4010-85bf-c31dc5dce4ba"
  },
  {
    "name": "PERCENTILE.INC",
    "syntax": "PERCENTILE.INC(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the k-th percentile of values in a range.",
    "longDescription": "Returns the k-th percentile of values in a range. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTILE.INC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERCENTILE.INC over the given cell values: returns the k-th percentile of values in a range."
      }
    ],
    "keywords": [
      "percentile.inc",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentile-inc-function-680f9539-45eb-410b-9a5e-c1355e5fe2ed"
  },
  {
    "name": "PERCENTILE",
    "syntax": "PERCENTILE(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the k-th percentile of values in a range.",
    "longDescription": "Returns the k-th percentile of values in a range. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTILE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERCENTILE over the given cell values: returns the k-th percentile of values in a range."
      }
    ],
    "keywords": [
      "percentile",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentile-function-91b43a53-543c-4708-93de-d626debdddca"
  },
  {
    "name": "PERCENTOF",
    "syntax": "PERCENTOF(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Sums the values in the subset and divides it by all the values.",
    "longDescription": "Sums the values in the subset and divides it by all the values. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTOF(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function PERCENTOF to calculate: sums the values in the subset and divides it by all the values."
      }
    ],
    "keywords": [
      "percentof",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentof-function-7c66da0a-ac30-45d0-bfc7-834a8bd7c962"
  },
  {
    "name": "PERCENTRANK.EXC",
    "syntax": "PERCENTRANK.EXC(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the rank of a value in a data set as a percentage (0..1, exclusive) of the data set.",
    "longDescription": "Returns the rank of a value in a data set as a percentage (0..1, exclusive) of the data set. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTRANK.EXC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERCENTRANK.EXC over the given cell values: returns the rank of a value in a data set as a percentage (0..1, exclusive) of the data set."
      }
    ],
    "keywords": [
      "percentrank.exc",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentrank-exc-function-d8afee96-b7e2-4a2f-8c01-8fcdedaa6314"
  },
  {
    "name": "PERCENTRANK.INC",
    "syntax": "PERCENTRANK.INC(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the percentage rank of a value in a data set.",
    "longDescription": "Returns the percentage rank of a value in a data set. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTRANK.INC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERCENTRANK.INC over the given cell values: returns the percentage rank of a value in a data set."
      }
    ],
    "keywords": [
      "percentrank.inc",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentrank-inc-function-149592c9-00c0-49ba-86c1-c1f45b80463a"
  },
  {
    "name": "PERCENTRANK",
    "syntax": "PERCENTRANK(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the percentage rank of a value in a data set.",
    "longDescription": "Returns the percentage rank of a value in a data set. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERCENTRANK(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERCENTRANK over the given cell values: returns the percentage rank of a value in a data set."
      }
    ],
    "keywords": [
      "percentrank",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/percentrank-function-f1b5836c-9619-4847-9fc9-080ec9024442"
  },
  {
    "name": "PERMUT",
    "syntax": "PERMUT(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the number of permutations for a given number of objects.",
    "longDescription": "Returns the number of permutations for a given number of objects. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERMUT(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERMUT over the given cell values: returns the number of permutations for a given number of objects."
      }
    ],
    "keywords": [
      "permut",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/permut-function-3bd1cb9a-2880-41ab-a197-f246a7a602d3"
  },
  {
    "name": "PERMUTATIONA",
    "syntax": "PERMUTATIONA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the number of permutations for a given number of objects (with repetitions) that can be selected from the total objects.",
    "longDescription": "Returns the number of permutations for a given number of objects (with repetitions) that can be selected from the total objects. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PERMUTATIONA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PERMUTATIONA over the given cell values: returns the number of permutations for a given number of objects (with repetitions) that can be selected from the total objects."
      }
    ],
    "keywords": [
      "permutationa",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/permutationa-function-6c7d7fdc-d657-44e6-aa19-2857b25cae4e"
  },
  {
    "name": "PHI",
    "syntax": "PHI(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the value of the density function for a standard normal distribution.",
    "longDescription": "Returns the value of the density function for a standard normal distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PHI(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PHI over the given cell values: returns the value of the density function for a standard normal distribution."
      }
    ],
    "keywords": [
      "phi",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/phi-function-23e49bc6-a8e8-402d-98d3-9ded87f6295c"
  },
  {
    "name": "PHONETIC",
    "syntax": "PHONETIC(text_string, [args])",
    "category": "Text",
    "shortDescription": "Extracts the phonetic (furigana) characters from a text string.",
    "longDescription": "Extracts the phonetic (furigana) characters from a text string. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PHONETIC(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function PHONETIC to the text string: extracts the phonetic (furigana) characters from a text string."
      }
    ],
    "keywords": [
      "phonetic",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/phonetic-function-9a329dac-0c0f-42f8-9a55-639086988554"
  },
  {
    "name": "PIVOTBY",
    "syntax": "PIVOTBY(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Helps a user group, aggregate, sort, and filter data based on the row and column fields that you specify.",
    "longDescription": "Helps a user group, aggregate, sort, and filter data based on the row and column fields that you specify. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PIVOTBY(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using PIVOTBY: helps a user group, aggregate, sort, and filter data based on the row and column fields that you specify."
      }
    ],
    "keywords": [
      "pivotby",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/pivotby-function-de86516a-90ad-4ced-8522-3a25fac389cf"
  },
  {
    "name": "POISSON.DIST",
    "syntax": "POISSON.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the Poisson distribution.",
    "longDescription": "Returns the Poisson distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=POISSON.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the poisson distribution."
      }
    ],
    "keywords": [
      "poisson.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/poisson-dist-function-8fe148ff-39a2-46cb-abf3-7772695d9636"
  },
  {
    "name": "POISSON",
    "syntax": "POISSON(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the Poisson distribution.",
    "longDescription": "Returns the Poisson distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=POISSON(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function POISSON over the given cell values: returns the poisson distribution."
      }
    ],
    "keywords": [
      "poisson",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/poisson-function-d81f7294-9d7c-4f75-bc23-80aa8624173a"
  },
  {
    "name": "PPMT",
    "syntax": "PPMT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the payment on the principal for an investment for a given period.",
    "longDescription": "Returns the payment on the principal for an investment for a given period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PPMT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using PPMT: returns the payment on the principal for an investment for a given period."
      }
    ],
    "keywords": [
      "ppmt",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ppmt-function-c370d9e3-7749-4ca4-beea-b06c6ac95e1b"
  },
  {
    "name": "PRICE",
    "syntax": "PRICE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the price per $100 face value of a security that pays periodic interest.",
    "longDescription": "Returns the price per $100 face value of a security that pays periodic interest. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PRICE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using PRICE: returns the price per $100 face value of a security that pays periodic interest."
      }
    ],
    "keywords": [
      "price",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/price-function-3ea9deac-8dfa-436f-a7c8-17ea02c21b0a"
  },
  {
    "name": "PRICEDISC",
    "syntax": "PRICEDISC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the price per $100 face value of a discounted security.",
    "longDescription": "Returns the price per $100 face value of a discounted security. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PRICEDISC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using PRICEDISC: returns the price per $100 face value of a discounted security."
      }
    ],
    "keywords": [
      "pricedisc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/pricedisc-function-d06ad7c1-380e-4be7-9fd9-75e3079acfd3"
  },
  {
    "name": "PRICEMAT",
    "syntax": "PRICEMAT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the price per $100 face value of a security that pays interest at maturity.",
    "longDescription": "Returns the price per $100 face value of a security that pays interest at maturity. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PRICEMAT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using PRICEMAT: returns the price per $100 face value of a security that pays interest at maturity."
      }
    ],
    "keywords": [
      "pricemat",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/pricemat-function-52c3b4da-bc7e-476a-989f-a95f675cae77"
  },
  {
    "name": "PROB",
    "syntax": "PROB(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the probability that values in a range are between two limits.",
    "longDescription": "Returns the probability that values in a range are between two limits. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=PROB(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function PROB over the given cell values: returns the probability that values in a range are between two limits."
      }
    ],
    "keywords": [
      "prob",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/prob-function-9ac30561-c81c-4259-8253-34f0a238fc49"
  },
  {
    "name": "QUARTILE",
    "syntax": "QUARTILE(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the quartile of a data set.",
    "longDescription": "Returns the quartile of a data set. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=QUARTILE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function QUARTILE over the given cell values: returns the quartile of a data set."
      }
    ],
    "keywords": [
      "quartile",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/quartile-function-93cf8f62-60cd-4fdb-8a92-8451041e1a2a"
  },
  {
    "name": "QUARTILE.EXC",
    "syntax": "QUARTILE.EXC(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the quartile of the data set, based on percentile values from 0..1, exclusive.",
    "longDescription": "Returns the quartile of the data set, based on percentile values from 0..1, exclusive. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=QUARTILE.EXC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function QUARTILE.EXC over the given cell values: returns the quartile of the data set, based on percentile values from 0..1, exclusive."
      }
    ],
    "keywords": [
      "quartile.exc",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/quartile-exc-function-5a355b7a-840b-4a01-b0f1-f538c2864cad"
  },
  {
    "name": "QUARTILE.INC",
    "syntax": "QUARTILE.INC(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the quartile of a data set.",
    "longDescription": "Returns the quartile of a data set. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=QUARTILE.INC(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function QUARTILE.INC over the given cell values: returns the quartile of a data set."
      }
    ],
    "keywords": [
      "quartile.inc",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/quartile-inc-function-1bbacc80-5075-42f1-aed6-47d735c4819d"
  },
  {
    "name": "QUOTIENT",
    "syntax": "QUOTIENT(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the integer portion of a division.",
    "longDescription": "Returns the integer portion of a division. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=QUOTIENT(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function QUOTIENT to calculate: returns the integer portion of a division."
      }
    ],
    "keywords": [
      "quotient",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/quotient-function-9f7bf099-2a18-4282-8fa4-65290cc99dee"
  },
  {
    "name": "RADIANS",
    "syntax": "RADIANS(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Converts degrees to radians.",
    "longDescription": "Converts degrees to radians. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RADIANS(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function RADIANS to calculate: converts degrees to radians."
      }
    ],
    "keywords": [
      "radians",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/radians-function-ac409508-3d48-45f5-ac02-1497c92de5bf"
  },
  {
    "name": "RANK.AVG",
    "syntax": "RANK.AVG(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the rank of a number in a list of numbers.",
    "longDescription": "Returns the rank of a number in a list of numbers. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RANK.AVG(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function RANK.AVG over the given cell values: returns the rank of a number in a list of numbers."
      }
    ],
    "keywords": [
      "rank.avg",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/rank-avg-function-bd406a6f-eb38-4d73-aa8e-6d1c3c72e83a"
  },
  {
    "name": "RANK.EQ",
    "syntax": "RANK.EQ(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the rank of a number in a list of numbers.",
    "longDescription": "Returns the rank of a number in a list of numbers. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RANK.EQ(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function RANK.EQ over the given cell values: returns the rank of a number in a list of numbers."
      }
    ],
    "keywords": [
      "rank.eq",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/rank-eq-function-284858ce-8ef6-450e-b662-26245be04a40"
  },
  {
    "name": "RECEIVED",
    "syntax": "RECEIVED(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the amount received at maturity for a fully invested security.",
    "longDescription": "Returns the amount received at maturity for a fully invested security. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RECEIVED(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using RECEIVED: returns the amount received at maturity for a fully invested security."
      }
    ],
    "keywords": [
      "received",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/received-function-7a3f8b93-6611-4f81-8576-828312c9b5e5"
  },
  {
    "name": "REDUCE",
    "syntax": "REDUCE(value1, [value2], ...)",
    "category": "Logical",
    "shortDescription": "Reduces an array to an accumulated value by applying a LAMBDA to each value and returning the total value in the accumulator.",
    "longDescription": "Reduces an array to an accumulated value by applying a LAMBDA to each value and returning the total value in the accumulator. Classified under Microsoft Excel Logical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=REDUCE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function REDUCE over the given cell values: reduces an array to an accumulated value by applying a lambda to each value and returning the total value in the accumulator."
      }
    ],
    "keywords": [
      "reduce",
      "logical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/reduce-function-42e39910-b345-45f3-84b8-0642b568b7cb"
  },
  {
    "name": "REGEXEXTRACT",
    "syntax": "REGEXEXTRACT(text_string, [args])",
    "category": "Text",
    "shortDescription": "Extracts strings within the provided text that matches the pattern.",
    "longDescription": "Extracts strings within the provided text that matches the pattern. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=REGEXEXTRACT(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function REGEXEXTRACT to the text string: extracts strings within the provided text that matches the pattern."
      }
    ],
    "keywords": [
      "regexextract",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/regexextract-function-4b96c140-9205-4b6e-9fbe-6aa9e783ff57"
  },
  {
    "name": "REGEXREPLACE",
    "syntax": "REGEXREPLACE(text_string, [args])",
    "category": "Text",
    "shortDescription": "Replaces strings within the provided text that matches the pattern with replacement.",
    "longDescription": "Replaces strings within the provided text that matches the pattern with replacement. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=REGEXREPLACE(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function REGEXREPLACE to the text string: replaces strings within the provided text that matches the pattern with replacement."
      }
    ],
    "keywords": [
      "regexreplace",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/regexreplace-function-9c030bb2-5e47-4efc-bad5-4582d7100897"
  },
  {
    "name": "REGEXTEST",
    "syntax": "REGEXTEST(text_string, [args])",
    "category": "Text",
    "shortDescription": "Determines whether any part of text matches the pattern.",
    "longDescription": "Determines whether any part of text matches the pattern. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=REGEXTEST(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function REGEXTEST to the text string: determines whether any part of text matches the pattern."
      }
    ],
    "keywords": [
      "regextest",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/regextest-function-7d38200b-5e5c-4196-b4e6-9bff73afbd31"
  },
  {
    "name": "REGISTER.ID",
    "syntax": "REGISTER.ID(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns the register ID of the specified dynamic link library (DLL) or code resource that has been previously registered.",
    "longDescription": "Returns the register ID of the specified dynamic link library (DLL) or code resource that has been previously registered. Classified under Microsoft Excel Add-in and Automation functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=REGISTER.ID(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using REGISTER.ID: returns the register id of the specified dynamic link library (dll) or code resource that has been previously registered."
      }
    ],
    "keywords": [
      "register.id",
      "add-in and automation",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/register-id-function-f8f0af0f-fd66-4704-a0f2-87b27b175b50"
  },
  {
    "name": "REPLACEREPLACEB",
    "syntax": "REPLACEREPLACEB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Replaces characters within text.",
    "longDescription": "Replaces characters within text. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=REPLACEREPLACEB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function REPLACEREPLACEB to the text string: replaces characters within text."
      }
    ],
    "keywords": [
      "replacereplaceb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/replace-function-8d799074-2425-4a8a-84bc-82472868878a"
  },
  {
    "name": "RIGHTRIGHTB",
    "syntax": "RIGHTRIGHTB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Returns the rightmost characters from a text value.",
    "longDescription": "Returns the rightmost characters from a text value. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RIGHTRIGHTB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function RIGHTRIGHTB to the text string: returns the rightmost characters from a text value."
      }
    ],
    "keywords": [
      "rightrightb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/right-function-240267ee-9afa-4639-a02b-f19e1786cf2f"
  },
  {
    "name": "ROMAN",
    "syntax": "ROMAN(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Converts an arabic numeral to roman, as text.",
    "longDescription": "Converts an arabic numeral to roman, as text. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ROMAN(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function ROMAN to calculate: converts an arabic numeral to roman, as text."
      }
    ],
    "keywords": [
      "roman",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/roman-function-d6b0b99e-de46-4704-a518-b45a0f8b56f5"
  },
  {
    "name": "RRI",
    "syntax": "RRI(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns an equivalent interest rate for the growth of an investment.",
    "longDescription": "Returns an equivalent interest rate for the growth of an investment. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RRI(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using RRI: returns an equivalent interest rate for the growth of an investment."
      }
    ],
    "keywords": [
      "rri",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/rri-function-6f5822d8-7ef1-4233-944c-79e8172930f4"
  },
  {
    "name": "RSQ",
    "syntax": "RSQ(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the square of the Pearson product moment correlation coefficient.",
    "longDescription": "Returns the square of the Pearson product moment correlation coefficient. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RSQ(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function RSQ over the given cell values: returns the square of the pearson product moment correlation coefficient."
      }
    ],
    "keywords": [
      "rsq",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/rsq-function-d7161715-250d-4a01-b80d-a8364f2be08f"
  },
  {
    "name": "RTD",
    "syntax": "RTD(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Retrieves real-time data from a program that supports COM automation.",
    "longDescription": "Retrieves real-time data from a program that supports COM automation. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=RTD(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using RTD: retrieves real-time data from a program that supports com automation."
      }
    ],
    "keywords": [
      "rtd",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/rtd-function-e0cc001a-56f0-470a-9b19-9455dc0eb593"
  },
  {
    "name": "SCAN",
    "syntax": "SCAN(value1, [value2], ...)",
    "category": "Logical",
    "shortDescription": "Scans an array by applying a LAMBDA to each value and returns an array that has each intermediate value.",
    "longDescription": "Scans an array by applying a LAMBDA to each value and returns an array that has each intermediate value. Classified under Microsoft Excel Logical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SCAN(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function SCAN over the given cell values: scans an array by applying a lambda to each value and returns an array that has each intermediate value."
      }
    ],
    "keywords": [
      "scan",
      "logical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/scan-function-d58dfd11-9969-4439-b2dc-e7062724de29"
  },
  {
    "name": "SEARCHSEARCHB",
    "syntax": "SEARCHSEARCHB(text_string, [args])",
    "category": "Text",
    "shortDescription": "Finds one text value within another (not case-sensitive).",
    "longDescription": "Finds one text value within another (not case-sensitive). Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SEARCHSEARCHB(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function SEARCHSEARCHB to the text string: finds one text value within another (not case-sensitive)."
      }
    ],
    "keywords": [
      "searchsearchb",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/search-function-9ab04538-0e55-4719-a72e-b6f54513b495"
  },
  {
    "name": "SEC",
    "syntax": "SEC(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the secant of an angle.",
    "longDescription": "Returns the secant of an angle. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SEC(0.5)",
        "result": "0.5",
        "explanation": "Calculates the sec value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "sec",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sec-function-ff224717-9c87-4170-9b58-d069ced6d5f7"
  },
  {
    "name": "SECH",
    "syntax": "SECH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic secant of an angle.",
    "longDescription": "Returns the hyperbolic secant of an angle. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SECH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the sech value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "sech",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sech-function-e05a789f-5ff7-4d7f-984a-5edb9b09556f"
  },
  {
    "name": "SECOND",
    "syntax": "SECOND(serial_number)",
    "category": "Date & Time",
    "shortDescription": "Converts a serial number to a second.",
    "longDescription": "Converts a serial number to a second. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SECOND(\"15:30:45\")",
        "result": "45",
        "explanation": "Extracts the second component (45) from the time string."
      }
    ],
    "keywords": [
      "second",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/second-function-740d1cfc-553c-4099-b668-80eaa24e8af1"
  },
  {
    "name": "SERIESSUM",
    "syntax": "SERIESSUM(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sum of a power series based on the formula.",
    "longDescription": "Returns the sum of a power series based on the formula. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SERIESSUM(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SERIESSUM to calculate: returns the sum of a power series based on the formula."
      }
    ],
    "keywords": [
      "seriessum",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/seriessum-function-a3ab25b5-1093-4f5b-b084-96c49087f637"
  },
  {
    "name": "SHEET",
    "syntax": "SHEET(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the sheet number of the referenced sheet.",
    "longDescription": "Returns the sheet number of the referenced sheet. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SHEET(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function SHEET over the given cell values: returns the sheet number of the referenced sheet."
      }
    ],
    "keywords": [
      "sheet",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sheet-function-44718b6f-8b87-47a1-a9d6-b701c06cff24"
  },
  {
    "name": "SHEETS",
    "syntax": "SHEETS(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns the number of sheets in a reference.",
    "longDescription": "Returns the number of sheets in a reference. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SHEETS(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function SHEETS over the given cell values: returns the number of sheets in a reference."
      }
    ],
    "keywords": [
      "sheets",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sheets-function-770515eb-e1e8-45ce-8066-b557e5e4b80b"
  },
  {
    "name": "SIGN",
    "syntax": "SIGN(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sign of a number.",
    "longDescription": "Returns the sign of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SIGN(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SIGN to calculate: returns the sign of a number."
      }
    ],
    "keywords": [
      "sign",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sign-function-109c932d-fcdc-4023-91f1-2dd0e916a1d8"
  },
  {
    "name": "SIN",
    "syntax": "SIN(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sine of the given angle.",
    "longDescription": "Returns the sine of the given angle. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SIN(0.5)",
        "result": "0.4794",
        "explanation": "Calculates the sin value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "sin",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sin-function-cf0e3432-8b9e-483c-bc55-a76651c95602"
  },
  {
    "name": "SINH",
    "syntax": "SINH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic sine of a number.",
    "longDescription": "Returns the hyperbolic sine of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SINH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the sinh value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "sinh",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sinh-function-1e4e8b9f-2b65-43fc-ab8a-0a37f4081fa7"
  },
  {
    "name": "SKEW",
    "syntax": "SKEW(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the skewness of a distribution.",
    "longDescription": "Returns the skewness of a distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SKEW(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function SKEW over the given cell values: returns the skewness of a distribution."
      }
    ],
    "keywords": [
      "skew",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/skew-function-bdf49d86-b1ef-4804-a046-28eaea69c9fa"
  },
  {
    "name": "SKEW.P",
    "syntax": "SKEW.P(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the skewness of a distribution based on a population: a characterization of the degree of asymmetry of a distribution around its mean.",
    "longDescription": "Returns the skewness of a distribution based on a population: a characterization of the degree of asymmetry of a distribution around its mean. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SKEW.P(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function SKEW.P over the given cell values: returns the skewness of a distribution based on a population: a characterization of the degree of asymmetry of a distribution around its mean."
      }
    ],
    "keywords": [
      "skew.p",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/skew-p-function-76530a5c-99b9-48a1-8392-26632d542fcb"
  },
  {
    "name": "SLN",
    "syntax": "SLN(cost, salvage, life)",
    "category": "Financial",
    "shortDescription": "Returns the straight-line depreciation of an asset for one period.",
    "longDescription": "Returns the straight-line depreciation of an asset for one period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SLN(10000, 1000, 5)",
        "result": "1800",
        "explanation": "Calculates the straight-line depreciation of an asset costing $10,000, salvage value $1,000, and useful life of 5 years."
      }
    ],
    "keywords": [
      "sln",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sln-function-cdb666e5-c1c6-40a7-806a-e695edc2f1c8"
  },
  {
    "name": "SLOPE",
    "syntax": "SLOPE(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the slope of the linear regression line.",
    "longDescription": "Returns the slope of the linear regression line. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SLOPE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function SLOPE over the given cell values: returns the slope of the linear regression line."
      }
    ],
    "keywords": [
      "slope",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/slope-function-11fb8f97-3117-4813-98aa-61d7e01276b9"
  },
  {
    "name": "SQRTPI",
    "syntax": "SQRTPI(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the square root of (number * pi).",
    "longDescription": "Returns the square root of (number * pi). Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SQRTPI(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SQRTPI to calculate: returns the square root of (number * pi)."
      }
    ],
    "keywords": [
      "sqrtpi",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sqrtpi-function-1fb4e63f-9b51-46d6-ad68-b3e7a8b519b4"
  },
  {
    "name": "STANDARDIZE",
    "syntax": "STANDARDIZE(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns a normalized value.",
    "longDescription": "Returns a normalized value. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STANDARDIZE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STANDARDIZE over the given cell values: returns a normalized value."
      }
    ],
    "keywords": [
      "standardize",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/standardize-function-81d66554-2d54-40ec-ba83-6437108ee775"
  },
  {
    "name": "STDEV",
    "syntax": "STDEV(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Estimates standard deviation based on a sample.",
    "longDescription": "Estimates standard deviation based on a sample. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STDEV(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STDEV over the given cell values: estimates standard deviation based on a sample."
      }
    ],
    "keywords": [
      "stdev",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stdev-function-51fecaaa-231e-4bbb-9230-33650a72c9b0"
  },
  {
    "name": "STDEV.P",
    "syntax": "STDEV.P(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates standard deviation based on the entire population.",
    "longDescription": "Calculates standard deviation based on the entire population. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STDEV.P(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STDEV.P over the given cell values: calculates standard deviation based on the entire population."
      }
    ],
    "keywords": [
      "stdev.p",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stdev-p-function-6e917c05-31a0-496f-ade7-4f4e7462f285"
  },
  {
    "name": "STDEV.S",
    "syntax": "STDEV.S(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Estimates standard deviation based on a sample.",
    "longDescription": "Estimates standard deviation based on a sample. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STDEV.S(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STDEV.S over the given cell values: estimates standard deviation based on a sample."
      }
    ],
    "keywords": [
      "stdev.s",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stdev-s-function-7d69cf97-0c1f-4acf-be27-f3e83904cc23"
  },
  {
    "name": "STDEVA",
    "syntax": "STDEVA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Estimates standard deviation based on a sample, including numbers, text, and logical values.",
    "longDescription": "Estimates standard deviation based on a sample, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STDEVA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STDEVA over the given cell values: estimates standard deviation based on a sample, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "stdeva",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stdeva-function-5ff38888-7ea5-48de-9a6d-11ed73b29e9d"
  },
  {
    "name": "STDEVP",
    "syntax": "STDEVP(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates standard deviation based on the entire population.",
    "longDescription": "Calculates standard deviation based on the entire population. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STDEVP(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STDEVP over the given cell values: calculates standard deviation based on the entire population."
      }
    ],
    "keywords": [
      "stdevp",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stdevp-function-1f7c1c88-1bec-4422-8242-e9f7dc8bb195"
  },
  {
    "name": "STDEVPA",
    "syntax": "STDEVPA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates standard deviation based on the entire population, including numbers, text, and logical values.",
    "longDescription": "Calculates standard deviation based on the entire population, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STDEVPA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STDEVPA over the given cell values: calculates standard deviation based on the entire population, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "stdevpa",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stdevpa-function-5578d4d6-455a-4308-9991-d405afe2c28c"
  },
  {
    "name": "STEYX",
    "syntax": "STEYX(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the standard error of the predicted y-value for each x in the regression.",
    "longDescription": "Returns the standard error of the predicted y-value for each x in the regression. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STEYX(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STEYX over the given cell values: returns the standard error of the predicted y-value for each x in the regression."
      }
    ],
    "keywords": [
      "steyx",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/steyx-function-6ce74b2c-449d-4a6e-b9ac-f9cef5ba48ab"
  },
  {
    "name": "STOCKHISTORY",
    "syntax": "STOCKHISTORY(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Retrieves historical data about a financial instrument and loads it as an array.",
    "longDescription": "Retrieves historical data about a financial instrument and loads it as an array. Classified under Microsoft Excel Information functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=STOCKHISTORY(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function STOCKHISTORY over the given cell values: retrieves historical data about a financial instrument and loads it as an array."
      }
    ],
    "keywords": [
      "stockhistory",
      "information",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/stockhistory-function-1ac8b5b3-5f62-4d94-8ab8-7504ec7239a8"
  },
  {
    "name": "SUMSQ",
    "syntax": "SUMSQ(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sum of the squares of the arguments.",
    "longDescription": "Returns the sum of the squares of the arguments. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SUMSQ(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SUMSQ to calculate: returns the sum of the squares of the arguments."
      }
    ],
    "keywords": [
      "sumsq",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumsq-function-e3313c02-51cc-4963-aae6-31442d9ec307"
  },
  {
    "name": "SUMX2MY2",
    "syntax": "SUMX2MY2(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sum of the difference of squares of corresponding values in two arrays.",
    "longDescription": "Returns the sum of the difference of squares of corresponding values in two arrays. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SUMX2MY2(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SUMX2MY2 to calculate: returns the sum of the difference of squares of corresponding values in two arrays."
      }
    ],
    "keywords": [
      "sumx2my2",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumx2my2-function-9e599cc5-5399-48e9-a5e0-e37812dfa3e9"
  },
  {
    "name": "SUMX2PY2",
    "syntax": "SUMX2PY2(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sum of the sum of squares of corresponding values in two arrays.",
    "longDescription": "Returns the sum of the sum of squares of corresponding values in two arrays. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SUMX2PY2(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SUMX2PY2 to calculate: returns the sum of the sum of squares of corresponding values in two arrays."
      }
    ],
    "keywords": [
      "sumx2py2",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumx2py2-function-826b60b4-0aa2-4e5e-81d2-be704d3d786f"
  },
  {
    "name": "SUMXMY2",
    "syntax": "SUMXMY2(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Returns the sum of squares of differences of corresponding values in two arrays.",
    "longDescription": "Returns the sum of squares of differences of corresponding values in two arrays. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SUMXMY2(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function SUMXMY2 to calculate: returns the sum of squares of differences of corresponding values in two arrays."
      }
    ],
    "keywords": [
      "sumxmy2",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/sumxmy2-function-9d144ac1-4d79-43de-b524-e2ecee23b299"
  },
  {
    "name": "SYD",
    "syntax": "SYD(cost, salvage, life, period)",
    "category": "Financial",
    "shortDescription": "Returns the sum-of-years' digits depreciation of an asset for a specified period.",
    "longDescription": "Returns the sum-of-years' digits depreciation of an asset for a specified period. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=SYD(10000, 1000, 5, 1)",
        "result": "3000",
        "explanation": "Calculates the sum-of-years-digits depreciation of an asset for period 1."
      }
    ],
    "keywords": [
      "syd",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/syd-function-069f8106-b60b-4ca2-98e0-2a0f206bdb27"
  },
  {
    "name": "TAN",
    "syntax": "TAN(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the tangent of a number.",
    "longDescription": "Returns the tangent of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TAN(0.5)",
        "result": "0.5463",
        "explanation": "Calculates the tan value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "tan",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tan-function-08851a40-179f-4052-b789-d7f699447401"
  },
  {
    "name": "TANH",
    "syntax": "TANH(number)",
    "category": "Math & Trig",
    "shortDescription": "Returns the hyperbolic tangent of a number.",
    "longDescription": "Returns the hyperbolic tangent of a number. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TANH(0.5)",
        "result": "0.5",
        "explanation": "Calculates the tanh value of the angle 0.5 (expressed in radians)."
      }
    ],
    "keywords": [
      "tanh",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tanh-function-017222f0-a0c3-4f69-9787-b3202295dc6c"
  },
  {
    "name": "TAKE",
    "syntax": "TAKE(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Returns a specified number of contiguous rows or columns from the start or end of an array.",
    "longDescription": "Returns a specified number of contiguous rows or columns from the start or end of an array. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TAKE(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using TAKE: returns a specified number of contiguous rows or columns from the start or end of an array."
      }
    ],
    "keywords": [
      "take",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/take-function-25382ff1-5da1-4f78-ab43-f33bd2e4e003"
  },
  {
    "name": "TBILLEQ",
    "syntax": "TBILLEQ(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the bond-equivalent yield for a Treasury bill.",
    "longDescription": "Returns the bond-equivalent yield for a Treasury bill. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TBILLEQ(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using TBILLEQ: returns the bond-equivalent yield for a treasury bill."
      }
    ],
    "keywords": [
      "tbilleq",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tbilleq-function-2ab72d90-9b4d-4efe-9fc2-0f81f2c19c8c"
  },
  {
    "name": "TBILLPRICE",
    "syntax": "TBILLPRICE(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the price per $100 face value for a Treasury bill.",
    "longDescription": "Returns the price per $100 face value for a Treasury bill. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TBILLPRICE(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using TBILLPRICE: returns the price per $100 face value for a treasury bill."
      }
    ],
    "keywords": [
      "tbillprice",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tbillprice-function-eacca992-c29d-425a-9eb8-0513fe6035a2"
  },
  {
    "name": "TBILLYIELD",
    "syntax": "TBILLYIELD(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the yield for a Treasury bill.",
    "longDescription": "Returns the yield for a Treasury bill. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TBILLYIELD(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using TBILLYIELD: returns the yield for a treasury bill."
      }
    ],
    "keywords": [
      "tbillyield",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tbillyield-function-6d381232-f4b0-4cd5-8e97-45b9c03468ba"
  },
  {
    "name": "T.DIST",
    "syntax": "T.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the Percentage Points (probability) for the Student t-distribution.",
    "longDescription": "Returns the Percentage Points (probability) for the Student t-distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=T.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the percentage points (probability) for the student t-distribution."
      }
    ],
    "keywords": [
      "t.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/t-dist-function-4329459f-ae91-48c2-bba8-1ead1c6c21b2"
  },
  {
    "name": "T.DIST.2T",
    "syntax": "T.DIST.2T(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the Percentage Points (probability) for the Student t-distribution.",
    "longDescription": "Returns the Percentage Points (probability) for the Student t-distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=T.DIST.2T(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the percentage points (probability) for the student t-distribution."
      }
    ],
    "keywords": [
      "t.dist.2t",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/t-dist-2t-function-198e9340-e360-4230-bd21-f52f22ff5c28"
  },
  {
    "name": "T.DIST.RT",
    "syntax": "T.DIST.RT(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the Student's t-distribution.",
    "longDescription": "Returns the Student's t-distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=T.DIST.RT(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the student's t-distribution."
      }
    ],
    "keywords": [
      "t.dist.rt",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/t-dist-rt-function-20a30020-86f9-4b35-af1f-7ef6ae683eda"
  },
  {
    "name": "TDIST",
    "syntax": "TDIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the Student's t-distribution.",
    "longDescription": "Returns the Student's t-distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TDIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the student's t-distribution."
      }
    ],
    "keywords": [
      "tdist",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tdist-function-630a7695-4021-4853-9468-4a1f9dcdd192"
  },
  {
    "name": "TEXTAFTER",
    "syntax": "TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])",
    "category": "Text",
    "shortDescription": "Returns text that occurs after given character or string.",
    "longDescription": "Returns text that occurs after given character or string. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TEXTAFTER(\"John Doe\", \" \")",
        "result": "\"Doe\"",
        "explanation": "Extracts the substring appearing after the first space character."
      }
    ],
    "keywords": [
      "textafter",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/textafter-function-c8db2546-5b51-416a-9690-c7e6722e90b4"
  },
  {
    "name": "TEXTBEFORE",
    "syntax": "TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])",
    "category": "Text",
    "shortDescription": "Returns text that occurs before a given character or string.",
    "longDescription": "Returns text that occurs before a given character or string. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TEXTBEFORE(\"John Doe\", \" \")",
        "result": "\"John\"",
        "explanation": "Extracts the substring appearing before the first space character."
      }
    ],
    "keywords": [
      "textbefore",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/textbefore-function-d099c28a-dba8-448e-ac6c-f086d0fa1b29"
  },
  {
    "name": "TEXTSPLIT",
    "syntax": "TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])",
    "category": "Text",
    "shortDescription": "Splits text strings by using column and row delimiters.",
    "longDescription": "Splits text strings by using column and row delimiters. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TEXTSPLIT(\"A,B,C\", \",\")",
        "result": "Spilled Row {\"A\", \"B\", \"C\"}",
        "explanation": "Splits the text string by the comma delimiter into a spilled row array."
      }
    ],
    "keywords": [
      "textsplit",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/textsplit-function-b1ca414e-4c21-4ca0-b1b7-bdecace8a6e7"
  },
  {
    "name": "TIMEVALUE",
    "syntax": "TIMEVALUE(date_value, [args])",
    "category": "Date & Time",
    "shortDescription": "Converts a time in the form of text to a serial number.",
    "longDescription": "Converts a time in the form of text to a serial number. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TIMEVALUE(TODAY())",
        "result": "Value",
        "explanation": "Evaluates date/time operations using TIMEVALUE: converts a time in the form of text to a serial number."
      }
    ],
    "keywords": [
      "timevalue",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/timevalue-function-0b615c12-33d8-4431-bf3d-f3eb6d186645"
  },
  {
    "name": "T.INV",
    "syntax": "T.INV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the t-value of the Student's t-distribution as a function of the probability and the degrees of freedom.",
    "longDescription": "Returns the t-value of the Student's t-distribution as a function of the probability and the degrees of freedom. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=T.INV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the t-value of the student's t-distribution as a function of the probability and the degrees of freedom."
      }
    ],
    "keywords": [
      "t.inv",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/t-inv-function-2908272b-4e61-4942-9df9-a25fec9b0e2e"
  },
  {
    "name": "T.INV.2T",
    "syntax": "T.INV.2T(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the Student's t-distribution.",
    "longDescription": "Returns the inverse of the Student's t-distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=T.INV.2T(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the student's t-distribution."
      }
    ],
    "keywords": [
      "t.inv.2t",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/t-inv-2t-function-ce72ea19-ec6c-4be7-bed2-b9baf2264f17"
  },
  {
    "name": "TINV",
    "syntax": "TINV(probability, [parameters])",
    "category": "Statistical",
    "shortDescription": "Returns the inverse of the Student's t-distribution.",
    "longDescription": "Returns the inverse of the Student's t-distribution. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TINV(0.95, 0, 1)",
        "result": "1.6449",
        "explanation": "Calculates the inverse statistical distribution function for probability 0.95: returns the inverse of the student's t-distribution."
      }
    ],
    "keywords": [
      "tinv",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/tinv-function-a7c85b9d-90f5-41fe-9ca5-1cd2f3e1ed7c"
  },
  {
    "name": "TRANSLATE",
    "syntax": "TRANSLATE(text_string, [args])",
    "category": "Text",
    "shortDescription": "Translates a text from one language to another.",
    "longDescription": "Translates a text from one language to another. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TRANSLATE(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function TRANSLATE to the text string: translates a text from one language to another."
      }
    ],
    "keywords": [
      "translate",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/translate-function-d34f71c7-2ffe-409a-9a63-5eb5e91aa3dd"
  },
  {
    "name": "TREND",
    "syntax": "TREND(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns values along a linear trend.",
    "longDescription": "Returns values along a linear trend. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TREND(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function TREND over the given cell values: returns values along a linear trend."
      }
    ],
    "keywords": [
      "trend",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/trend-function-e2f135f0-8827-4096-9873-9a7cf7b51ef1"
  },
  {
    "name": "TRIMMEAN",
    "syntax": "TRIMMEAN(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the mean of the interior of a data set.",
    "longDescription": "Returns the mean of the interior of a data set. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TRIMMEAN(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function TRIMMEAN over the given cell values: returns the mean of the interior of a data set."
      }
    ],
    "keywords": [
      "trimmean",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/trimmean-function-d90c9878-a119-4746-88fa-63d988f511d3"
  },
  {
    "name": "TRIMRANGE",
    "syntax": "TRIMRANGE(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Scans in from the edges of a range or array until it finds a non-blank cell (or value), it then excludes those blank rows or columns.",
    "longDescription": "Scans in from the edges of a range or array until it finds a non-blank cell (or value), it then excludes those blank rows or columns. Classified under Microsoft Excel Lookup and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TRIMRANGE(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using TRIMRANGE: scans in from the edges of a range or array until it finds a non-blank cell (or value), it then excludes those blank rows or columns."
      }
    ],
    "keywords": [
      "trimrange",
      "lookup and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/trimrange-function-d7812248-3bc5-4c6b-901c-1afa9564f999"
  },
  {
    "name": "TRUNC",
    "syntax": "TRUNC(number1, [number2], ...)",
    "category": "Math & Trig",
    "shortDescription": "Truncates a number to an integer.",
    "longDescription": "Truncates a number to an integer. Classified under Microsoft Excel Math and trigonometry functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TRUNC(10, 20)",
        "result": "30",
        "explanation": "Applies the mathematical function TRUNC to calculate: truncates a number to an integer."
      }
    ],
    "keywords": [
      "trunc",
      "math and trigonometry",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/trunc-function-8b86a64c-3127-43db-ba14-aa5ceb292721"
  },
  {
    "name": "T.TEST",
    "syntax": "T.TEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the probability associated with a Student's t-test.",
    "longDescription": "Returns the probability associated with a Student's t-test. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=T.TEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function T.TEST over the given cell values: returns the probability associated with a student's t-test."
      }
    ],
    "keywords": [
      "t.test",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/t-test-function-d4e08ec3-c545-485f-962e-276f7cbed055"
  },
  {
    "name": "TTEST",
    "syntax": "TTEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the probability associated with a Student's t-test.",
    "longDescription": "Returns the probability associated with a Student's t-test. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=TTEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function TTEST over the given cell values: returns the probability associated with a student's t-test."
      }
    ],
    "keywords": [
      "ttest",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ttest-function-1696ffc1-4811-40fd-9d13-a0eaad83c7ae"
  },
  {
    "name": "UNICHAR",
    "syntax": "UNICHAR(text_string, [args])",
    "category": "Text",
    "shortDescription": "Returns the Unicode character that is references by the given numeric value.",
    "longDescription": "Returns the Unicode character that is references by the given numeric value. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=UNICHAR(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function UNICHAR to the text string: returns the unicode character that is references by the given numeric value."
      }
    ],
    "keywords": [
      "unichar",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/unichar-function-ffeb64f5-f131-44c6-b332-5cd72f0659b8"
  },
  {
    "name": "UNICODE",
    "syntax": "UNICODE(text_string, [args])",
    "category": "Text",
    "shortDescription": "Returns the number (code point) that corresponds to the first character of the text.",
    "longDescription": "Returns the number (code point) that corresponds to the first character of the text. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=UNICODE(\"Hello World\")",
        "result": "\"Hello World\"",
        "explanation": "Applies the text transformation function UNICODE to the text string: returns the number (code point) that corresponds to the first character of the text."
      }
    ],
    "keywords": [
      "unicode",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/unicode-function-adb74aaa-a2a5-4dde-aff6-966e4e81f16f"
  },
  {
    "name": "VALUETOTEXT",
    "syntax": "VALUETOTEXT(value, [format])",
    "category": "Text",
    "shortDescription": "Returns text from any specified value.",
    "longDescription": "Returns text from any specified value. Classified under Microsoft Excel Text functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VALUETOTEXT(150.5)",
        "result": "\"150.5\"",
        "explanation": "Converts the numeric value 150.5 into its string/text representation."
      }
    ],
    "keywords": [
      "valuetotext",
      "text",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/valuetotext-function-5fff61a2-301a-4ab2-9ffa-0a5242a08fea"
  },
  {
    "name": "VAR",
    "syntax": "VAR(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Estimates variance based on a sample.",
    "longDescription": "Estimates variance based on a sample. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VAR(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function VAR over the given cell values: estimates variance based on a sample."
      }
    ],
    "keywords": [
      "var",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/var-function-1f2b7ab2-954d-4e17-ba2c-9e58b15a7da2"
  },
  {
    "name": "VAR.P",
    "syntax": "VAR.P(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates variance based on the entire population.",
    "longDescription": "Calculates variance based on the entire population. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VAR.P(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function VAR.P over the given cell values: calculates variance based on the entire population."
      }
    ],
    "keywords": [
      "var.p",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/var-p-function-73d1285c-108c-4843-ba5d-a51f90656f3a"
  },
  {
    "name": "VAR.S",
    "syntax": "VAR.S(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Estimates variance based on a sample.",
    "longDescription": "Estimates variance based on a sample. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VAR.S(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function VAR.S over the given cell values: estimates variance based on a sample."
      }
    ],
    "keywords": [
      "var.s",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/var-s-function-913633de-136b-449d-813e-65a00b2b990b"
  },
  {
    "name": "VARA",
    "syntax": "VARA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Estimates variance based on a sample, including numbers, text, and logical values.",
    "longDescription": "Estimates variance based on a sample, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VARA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function VARA over the given cell values: estimates variance based on a sample, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "vara",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/vara-function-3de77469-fa3a-47b4-85fd-81758a1e1d07"
  },
  {
    "name": "VARP",
    "syntax": "VARP(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates variance based on the entire population.",
    "longDescription": "Calculates variance based on the entire population. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VARP(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function VARP over the given cell values: calculates variance based on the entire population."
      }
    ],
    "keywords": [
      "varp",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/varp-function-26a541c4-ecee-464d-a731-bd4c575b1a6b"
  },
  {
    "name": "VARPA",
    "syntax": "VARPA(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates variance based on the entire population, including numbers, text, and logical values.",
    "longDescription": "Calculates variance based on the entire population, including numbers, text, and logical values. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VARPA(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function VARPA over the given cell values: calculates variance based on the entire population, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "varpa",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/varpa-function-59a62635-4e89-4fad-88ac-ce4dc0513b96"
  },
  {
    "name": "VDB",
    "syntax": "VDB(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the depreciation of an asset for a specified or partial period by using a declining balance method.",
    "longDescription": "Returns the depreciation of an asset for a specified or partial period by using a declining balance method. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=VDB(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using VDB: returns the depreciation of an asset for a specified or partial period by using a declining balance method."
      }
    ],
    "keywords": [
      "vdb",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/vdb-function-dde4e207-f3fa-488d-91d2-66d55e861d73"
  },
  {
    "name": "WEBSERVICE",
    "syntax": "WEBSERVICE(value1, [value2], ...)",
    "category": "Information",
    "shortDescription": "Returns data from a web service..",
    "longDescription": "Returns data from a web service.. Classified under Microsoft Excel Web functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=WEBSERVICE(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function WEBSERVICE over the given cell values: returns data from a web service.."
      }
    ],
    "keywords": [
      "webservice",
      "web",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/webservice-function-0546a35a-ecc6-4739-aed7-c0b7ce1562c4"
  },
  {
    "name": "WEIBULL",
    "syntax": "WEIBULL(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Calculates variance based on the entire population, including numbers, text, and logical values.",
    "longDescription": "Calculates variance based on the entire population, including numbers, text, and logical values. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=WEIBULL(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function WEIBULL over the given cell values: calculates variance based on the entire population, including numbers, text, and logical values."
      }
    ],
    "keywords": [
      "weibull",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/weibull-function-b83dc2c6-260b-4754-bef2-633196f6fdcc"
  },
  {
    "name": "WEIBULL.DIST",
    "syntax": "WEIBULL.DIST(x, mean, standard_dev, cumulative)",
    "category": "Statistical",
    "shortDescription": "Returns the Weibull distribution.",
    "longDescription": "Returns the Weibull distribution. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=WEIBULL.DIST(1.5, 0, 1, TRUE)",
        "result": "0.9332",
        "explanation": "Calculates the statistical distribution value at x = 1.5: returns the weibull distribution."
      }
    ],
    "keywords": [
      "weibull.dist",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/weibull-dist-function-4e783c39-9325-49be-bbc9-a83ef82b45db"
  },
  {
    "name": "WORKDAY.INTL",
    "syntax": "WORKDAY.INTL(date_value, [args])",
    "category": "Date & Time",
    "shortDescription": "Returns the serial number of the date before or after a specified number of workdays using parameters to indicate which and how many days are weekend days.",
    "longDescription": "Returns the serial number of the date before or after a specified number of workdays using parameters to indicate which and how many days are weekend days. Classified under Microsoft Excel Date and time functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=WORKDAY.INTL(TODAY())",
        "result": "Value",
        "explanation": "Evaluates date/time operations using WORKDAY.INTL: returns the serial number of the date before or after a specified number of workdays using parameters to indicate which and how many days are weekend days."
      }
    ],
    "keywords": [
      "workday.intl",
      "date and time",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/workday-intl-function-a378391c-9ba7-4678-8a39-39611a9bf81d"
  },
  {
    "name": "WRAPCOLS",
    "syntax": "WRAPCOLS(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Wraps the provided row or column of values by columns after a specified number of elements.",
    "longDescription": "Wraps the provided row or column of values by columns after a specified number of elements. Classified under Microsoft Excel Look and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=WRAPCOLS(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using WRAPCOLS: wraps the provided row or column of values by columns after a specified number of elements."
      }
    ],
    "keywords": [
      "wrapcols",
      "look and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/wrapcols-function-d038b05a-57b7-4ee0-be94-ded0792511e2"
  },
  {
    "name": "WRAPROWS",
    "syntax": "WRAPROWS(reference, [args])",
    "category": "Lookup & Reference",
    "shortDescription": "Wraps the provided row or column of values by rows after a specified number of elements.",
    "longDescription": "Wraps the provided row or column of values by rows after a specified number of elements. Classified under Microsoft Excel Look and reference functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=WRAPROWS(A1:B10)",
        "result": "Value",
        "explanation": "Performs reference lookup or coordinate retrieval using WRAPROWS: wraps the provided row or column of values by rows after a specified number of elements."
      }
    ],
    "keywords": [
      "wraprows",
      "look and reference",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/wraprows-function-796825f3-975a-4cee-9c84-1bbddf60ade0"
  },
  {
    "name": "XIRR",
    "syntax": "XIRR(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the internal rate of return for a schedule of cash flows that is not necessarily periodic.",
    "longDescription": "Returns the internal rate of return for a schedule of cash flows that is not necessarily periodic. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=XIRR(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using XIRR: returns the internal rate of return for a schedule of cash flows that is not necessarily periodic."
      }
    ],
    "keywords": [
      "xirr",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/xirr-function-de1242ec-6477-445b-b11b-a303ad9adc9d"
  },
  {
    "name": "XNPV",
    "syntax": "XNPV(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the net present value for a schedule of cash flows that is not necessarily periodic.",
    "longDescription": "Returns the net present value for a schedule of cash flows that is not necessarily periodic. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=XNPV(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using XNPV: returns the net present value for a schedule of cash flows that is not necessarily periodic."
      }
    ],
    "keywords": [
      "xnpv",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/xnpv-function-1b42bbf6-370f-4532-a0eb-d67c16b664b7"
  },
  {
    "name": "YIELD",
    "syntax": "YIELD(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the yield on a security that pays periodic interest.",
    "longDescription": "Returns the yield on a security that pays periodic interest. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=YIELD(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using YIELD: returns the yield on a security that pays periodic interest."
      }
    ],
    "keywords": [
      "yield",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/yield-function-f5f5ca43-c4bd-434f-8bd2-ed3c9727a4fe"
  },
  {
    "name": "YIELDDISC",
    "syntax": "YIELDDISC(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the annual yield for a discounted security; for example, a Treasury bill.",
    "longDescription": "Returns the annual yield for a discounted security; for example, a Treasury bill. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=YIELDDISC(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using YIELDDISC: returns the annual yield for a discounted security; for example, a treasury bill."
      }
    ],
    "keywords": [
      "yielddisc",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/yielddisc-function-a9dbdbae-7dae-46de-b995-615faffaaed7"
  },
  {
    "name": "YIELDMAT",
    "syntax": "YIELDMAT(rate, nper, pv, [fv], [type])",
    "category": "Financial",
    "shortDescription": "Returns the annual yield of a security that pays interest at maturity.",
    "longDescription": "Returns the annual yield of a security that pays interest at maturity. Classified under Microsoft Excel Financial functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=YIELDMAT(0.05, 12, -1000)",
        "result": "Value",
        "explanation": "Calculates periodic financial values using YIELDMAT: returns the annual yield of a security that pays interest at maturity."
      }
    ],
    "keywords": [
      "yieldmat",
      "financial",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/yieldmat-function-ba7d1809-0d33-4bcb-96c7-6c56ec62ef6f"
  },
  {
    "name": "Z.TEST",
    "syntax": "Z.TEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the one-tailed probability-value of a z-test.",
    "longDescription": "Returns the one-tailed probability-value of a z-test. Classified under Microsoft Excel Statistical functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=Z.TEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function Z.TEST over the given cell values: returns the one-tailed probability-value of a z-test."
      }
    ],
    "keywords": [
      "z.test",
      "statistical",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/z-test-function-d633d5a3-2031-4614-a016-92180ad82bee"
  },
  {
    "name": "ZTEST",
    "syntax": "ZTEST(value1, [value2], ...)",
    "category": "Statistical",
    "shortDescription": "Returns the one-tailed probability-value of a z-test.",
    "longDescription": "Returns the one-tailed probability-value of a z-test. Classified under Microsoft Excel Compatibility functions. For more details, consult the Microsoft Support documentation.",
    "examples": [
      {
        "formula": "=ZTEST(A1:A10)",
        "result": "Result",
        "explanation": "Evaluates the function ZTEST over the given cell values: returns the one-tailed probability-value of a z-test."
      }
    ],
    "keywords": [
      "ztest",
      "compatibility",
      "microsoft support",
      "built-in"
    ],
    "link": "https://support.microsoft.com/en-us/office/ztest-function-8f33be8a-6bd6-4ecc-8e3a-d9a4420c4a6a"
  }
];
