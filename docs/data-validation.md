# Data validation

Validation turns a column into a dropdown or constrains what can be typed into it.
Excel enforces the rule on input only; it does not re-check values already in the
cells, including the ones xlsxturbo wrote.

## Data Validation

Add dropdowns and input constraints. Unknown keys raise errors (see [Header Styling](formatting.md#header-styling)).

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'status': ['Open', 'Closed'],
    'score': [85, 92],
    'price': [19.99, 29.99],
    'code': ['ABC', 'XYZ']
})

xlsxturbo.df_to_xlsx(df, "validated.xlsx",
    validations={
        # Dropdown list
        'status': {
            'type': 'list',
            'values': ['Open', 'Closed', 'Pending', 'Review']
        },
        # Whole number range (0-100)
        'score': {
            'type': 'whole_number',
            'min': 0,
            'max': 100,
            'error_title': 'Invalid Score',
            'error_message': 'Score must be between 0 and 100'
        },
        # Decimal range
        'price': {
            'type': 'decimal',
            'min': 0.0,
            'max': 999.99
        },
        # Text length constraint
        'code': {
            'type': 'text_length',
            'min': 3,
            'max': 10
        }
    }
)
```

**Validation types:**

| Type | Aliases | Description | Options |
|------|---------|-------------|---------|
| `list` | - | Dropdown menu | `values` (non-empty list of strings without commas, max 255 chars total) |
| `whole_number` | `whole`, `integer` | Integer range | `min`, `max` |
| `decimal` | `number` | Decimal range | `min`, `max` |
| `text_length` | `textlength`, `length` | Character count | `min`, `max` |
| `date` | - | Date range | `min`, `max` (`date` or `datetime`) |
| `time` | - | Time-of-day range | `min`, `max` (`datetime.time`) |
| `custom` | - | Any condition | `formula` |
| `any` | - | No restriction, only a message | *(none)* |

A `list` takes either `values` or `source`. `source` reads the entries from cells or a
defined name, so it is not bound by the 255-character limit of `values`:
`'source': '=$H$1:$H$20'` or `'source': '=Departments'`.

The `whole_number`, `decimal`, `text_length`, `date` and `time` types also take
`criteria`, for every comparison Excel offers:

| Criteria | Operands |
|----------|----------|
| `between`, `not_between` | `min`, `max` |
| `equal_to`, `not_equal_to` | `value` |
| `greater_than`, `less_than` | `value` |
| `greater_than_or_equal_to`, `less_than_or_equal_to` | `value` |

The short forms `==`, `!=`, `>`, `<`, `>=` and `<=` work too. Without `criteria`, `min`
and `max` keep their meaning described in the notes below.

Any `min`, `max` or `value` may be a formula: a string that starts with `=`, such as a
cell reference (`'=$H$1'`) or an expression (`'=TODAY()'`). A `custom` rule's `formula`
must be true for an entry to be accepted; a relative reference in it, such as `A2`,
refers to the first data cell of the column and moves down with each row.

```python
import datetime
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'start': [datetime.date(2025, 3, 1)],
    'shift': [datetime.time(9, 0)],
    'qty': [5],
    'dept': ['Sales'],
    'sku': ['AB-1'],
    'note': [''],
})

xlsxturbo.df_to_xlsx(df, "rules.xlsx",
    validations={
        'start': {'type': 'date', 'min': datetime.date(2025, 1, 1), 'max': datetime.date(2025, 12, 31)},
        'shift': {'type': 'time', 'criteria': 'between',
                  'min': datetime.time(6, 0), 'max': datetime.time(22, 0)},
        'qty': {'type': 'whole_number', 'criteria': 'greater_than', 'value': 0,
                'error_style': 'warning', 'error_message': 'Quantities are usually positive'},
        'dept': {'type': 'list', 'source': '=$H$2:$H$9'},
        'sku': {'type': 'custom', 'formula': '=LEN(E2)=4'},
        'note': {'type': 'any', 'input_message': 'Free text, optional'},
    }
)
```

**Optional message options:**
- `input_title`, `input_message`: Prompt shown when cell is selected
- `error_title`, `error_message`: Message shown when invalid data is entered

Titles and messages can be supplied independently; every supplied value must be a string.

**Optional switches:**
- `error_style`: what Excel does with an invalid entry: `'stop'` (the default) refuses it, `'warning'` asks whether to keep it, `'information'` only tells
- `ignore_blank`: `False` refuses an empty entry; the default `True` accepts one
- `show_input_message`, `show_error_message`: `False` hides the message; with `show_error_message=False` Excel accepts invalid entries without a word
- `show_dropdown` (`list` only): `False` hides the dropdown arrow; the list still restricts the entry

**Notes:**
- Validations apply to the data rows of the specified column
- Column patterns work: `'score_*': {...}` matches all columns starting with `score_`
- With both `min` and `max` the rule is "between"; with only `min` it is "greater than or equal to", and with only `max` "less than or equal to"
- With neither bound, `whole_number` accepts any whole number from -2147483648 to 2147483647 and `text_length` any length; `decimal` needs at least one bound and raises `ConfigurationError` without one
- `whole_number` `min`/`max` are bounded to the i32 range (-2147483648 to 2147483647); a value outside that range raises `ValueError` naming the field and range
- `decimal` bounds must be finite numbers; `NaN` and infinity are refused
- A `decimal` bound may be at most 9.99999999999999E+307 either side of zero, Excel's largest number. Excel cannot open a workbook whose validation holds a larger one, such as `1e308` or `sys.float_info.max`, so such a bound raises `ConfigurationError`; to leave a side open, leave the bound out
- `min` above `max` is accepted and written as given; Excel opens the file, and the rule then rejects every entry
- Booleans are not numeric bounds, including for `whole_number`
- A string bound that does not start with `=` is not a formula and raises `ConfigurationError`, as before formulas were accepted; an empty formula and one longer than 255 characters, Excel's limit for a validation formula, are refused too
- Excel refuses an array constant such as `{1,2}` in a validation formula, wherever it stands (`'=A2={1,2}'`, `'=OR(A2={1,2})'`, `'=SUM({1,2})>A1'`), and offers to repair the file. Such a `formula`, `source`, bound or `value` raises `ConfigurationError`. Braces inside a `"..."` string or a quoted sheet name such as `'my{sheet'!A1` are text and are allowed. A worksheet formula, in `formula_columns` or a cell, may use an array constant
- `date` and `time` need at least one bound, or `criteria` with its operands. A `date` bound must be a `date` or `datetime` from 1900-03-01 to 9999-12-31; a `datetime` keeps its time of day
- `any` needs an input or error title or message: Excel drops an `any` rule without one, so the config raises `ConfigurationError`
- `source` and the `formula` of a `custom` rule must start with `=`
- List validation values are limited to 255 total characters (Excel limitation)
- A list value may not contain a comma: Excel splits the list at commas, so `"Smith, John"` would become two entries. Such a value, and an empty `values` list, raise `ConfigurationError`
- On a DataFrame with no data rows nothing is written, but the validations are still checked, including that each pattern matches a column
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode
