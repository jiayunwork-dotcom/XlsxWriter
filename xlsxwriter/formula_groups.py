###############################################################################
#
# formula_groups - Formula group isolation validation for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2025, John McNamara, jmcnamara@cpan.org
#

"""
Formula group isolation support for :class:`xlsxwriter.Workbook`.

When the ``formula_groups`` workbook option is enabled every formula that is
finally written out by a sheet listed in a group is checked.  A formula may
only reference sheets that belong to the same group as the sheet it is written
on, and any defined name it uses must resolve to a single definition whose
value is a sheet qualified address or range inside that same group.

The public entry point is :class:`FormulaGroupWorkbook` but the same
functionality is also wired into :class:`xlsxwriter.Workbook` through the
``formula_groups`` constructor option.
"""

# The functions allowed inside a validated formula (case-insensitive).
_ALLOWED_FUNCTIONS = frozenset(("SUM", "MIN", "MAX"))


def _column_index(letters):
    """Convert 1-3 A1 column letters to a zero based index, or None."""
    if not letters or len(letters) > 3:
        return None
    index = 0
    for char in letters:
        index = index * 26 + (ord(char.upper()) - ord("A") + 1)
    return index - 1


# Excel worksheet bounds.
_MAX_COL_INDEX = 16383  # Column XFD.
_MAX_ROW = 1048576


class FormulaGroupError(ValueError):
    """Raised (as a plain ``ValueError``) when a formula group is violated."""


def _is_defined_name(token):
    """Return True if *token* is syntactically usable as a defined name."""
    if not token:
        return False
    first = token[0]
    if not (first.isalpha() or first == "_" or first == "\\"):
        return False
    for char in token[1:]:
        if not (char.isalnum() or char in "_.\\"):
            return False
    return True


class _FormulaParser:
    """
    A small recursive descent parser for the restricted formula grammar.

    The grammar (ignoring case) is::

        formula    := expression
        expression := term (('+' | '-') term)*
        term       := factor (('*' | '/') factor)*
        factor     := ('+' | '-') factor
                     | number
                     | reference
                     | defined_name
                     | function '(' expression (',' expression)* ')'
                     | '(' expression ')'
        reference  := [sheet '!'] address [':' address]
        number     := decimal integer
    """

    def __init__(self, text, current_sheet, group_of_sheet, formula_kind,
                 location):
        self.text = text
        self.pos = 0
        self.length = len(text)
        self.current_sheet = current_sheet
        self.group_of_sheet = group_of_sheet
        self.formula_kind = formula_kind
        self.location = location
        # Parsed results.
        self.sheet_refs = set()
        self.defined_names = set()
        self.error = None

    # ------------------------------------------------------------------
    # Token level helpers.
    # ------------------------------------------------------------------
    def _fail(self, message):
        if self.error is None:
            where = f" in {self.formula_kind} formula"
            if self.location:
                where += f" at {self.location}"
            self.error = f"{message}{where}: '{self.text}'"
        # An error position that always stops the outer parse loop.
        return False

    def _peek(self):
        if self.pos < self.length:
            return self.text[self.pos]
        return ""

    def _skip_spaces(self):
        # Excel permits whitespace between tokens.  Spaces inside quoted
        # sheet names are preserved because those are consumed separately.
        while self.pos < self.length and self.text[self.pos] == " ":
            self.pos += 1

    def _parse_sheet_prefix(self):
        """
        Consume a sheet prefix and return the unescaped sheet name.

        Quoted names support doubled single quotes.  Returns ``None`` when
        there is no sheet prefix at the current position.
        """
        if self.pos >= self.length:
            return None

        if self.text[self.pos] == "'":
            start = self.pos + 1
            index = start
            chars = []
            while index < self.length:
                char = self.text[index]
                if char == "'":
                    # A doubled quote is an escaped single quote.
                    if index + 1 < self.length and self.text[index + 1] == "'":
                        chars.append(self.text[start:index])
                        chars.append("'")
                        index += 2
                        start = index
                        continue
                    chars.append(self.text[start:index])
                    name = "".join(chars)
                    # Require the closing quote to be followed by "!".
                    if index + 1 >= self.length or self.text[index + 1] != "!":
                        return None
                    self.pos = index + 2
                    return name
                index += 1
            # Unterminated quoted sheet name.
            return None

        # Unquoted prefix: letters, digits, underscore and dot then "!".
        index = self.pos
        while index < self.length and (
            self.text[index].isalnum() or self.text[index] in "_."
        ):
            index += 1
        if index > self.pos and index < self.length and self.text[index] == "!":
            name = self.text[self.pos:index]
            self.pos = index + 1
            return name
        return None

    def _parse_address(self):
        """Consume a bare A1 address (no sheet prefix) or return None."""
        self._skip_spaces()
        start = self.pos
        if self.pos < self.length and self.text[self.pos] == "$":
            self.pos += 1
        # Column letters.
        col_start = self.pos
        while self.pos < self.length and self.text[self.pos].isalpha():
            self.pos += 1
        col_letters = self.text[col_start:self.pos]
        if not col_letters or _column_index(col_letters) is None:
            self.pos = start
            return None
        if self.pos < self.length and self.text[self.pos] == "$":
            self.pos += 1
        # Row digits.
        row_start = self.pos
        while self.pos < self.length and self.text[self.pos].isdigit():
            self.pos += 1
        if self.pos == row_start:
            self.pos = start
            return None
        row_number = int(self.text[row_start:self.pos])
        if (
            _column_index(col_letters) > _MAX_COL_INDEX
            or not 1 <= row_number <= _MAX_ROW
        ):
            self.pos = start
            return None
        return self.text[start:self.pos]

    def _parse_identifier(self):
        """Consume a defined-name style identifier or return None."""
        start = self.pos
        if self.pos >= self.length:
            return None
        first = self.text[self.pos]
        if not (first.isalpha() or first in "_\\"):
            return None
        self.pos += 1
        while self.pos < self.length:
            char = self.text[self.pos]
            if char.isalnum() or char in "_.\\":
                self.pos += 1
            else:
                break
        return self.text[start:self.pos]

    # ------------------------------------------------------------------
    # Grammar rules.
    # ------------------------------------------------------------------
    def parse(self):
        if not self.text:
            self._fail("Empty formula")
            return self
        self._skip_spaces()
        self._parse_expression()
        if self.error is None:
            self._skip_spaces()
        if self.error is None and self.pos != self.length:
            self._fail(
                f"Unexpected character '{self.text[self.pos]}'"
            )
        return self

    def _parse_expression(self):
        if not self._parse_term():
            return False
        while self.error is None:
            self._skip_spaces()
            if self._peek() not in ("+", "-"):
                break
            self.pos += 1
            self._skip_spaces()
            if not self._parse_term():
                return False
        return self.error is None

    def _parse_term(self):
        if not self._parse_factor():
            return False
        while self.error is None:
            self._skip_spaces()
            if self._peek() not in ("*", "/"):
                break
            self.pos += 1
            self._skip_spaces()
            if not self._parse_factor():
                return False
        return self.error is None

    def _parse_factor(self):
        if self.error is not None:
            return False
        self._skip_spaces()
        char = self._peek()

        # Unary plus/minus (possibly repeated).  The operators are consumed
        # in a bounded loop so repeated signs cannot loop forever, then the
        # remaining operand is parsed with a single recursive call.
        unary_start = self.pos
        while char == "+" or char == "-":
            self.pos += 1
            char = self._peek()
        if self.pos != unary_start:
            if char == "":
                return self._fail("Missing operand after unary operator")
            return self._parse_factor()

        # Parenthesised expression.
        if char == "(":
            self.pos += 1
            self._skip_spaces()
            if not self._parse_expression():
                return False
            self._skip_spaces()
            if self._peek() != ")":
                return self._fail("Missing closing parenthesis")
            self.pos += 1
            return True

        # Decimal integer.
        if char.isdigit():
            start = self.pos
            while self.pos < self.length and self.text[self.pos].isdigit():
                self.pos += 1
            return True

        # Reference (with an optional sheet prefix) or a defined name.
        if self._parse_reference_or_name():
            return True
        return self._fail("Invalid formula token")

    def _parse_reference_or_name(self):
        start = self.pos
        sheet_name = self._parse_sheet_prefix()

        if sheet_name is not None:
            # A sheet prefix must be followed by an address, optionally as
            # the first end of a rectangular range.
            first = self._parse_address()
            if first is None:
                return self._fail(
                    f"Expected an A1 address after sheet name '{sheet_name}'"
                )
            self._record_sheet(sheet_name)
            self._skip_spaces()
            if self._peek() == ":":
                self.pos += 1
                second = self._parse_address()
                if second is None:
                    return self._fail("Expected an A1 address after ':'")
            return True

        # No sheet prefix: either a bare A1 address or a defined name.
        address = self._parse_address()
        if address is not None:
            # A bare first address refers to the current sheet and may be
            # the start of a same-sheet rectangular range.  The range end
            # must stay bare (it inherits the first address's sheet).
            self._skip_spaces()
            if self._peek() == ":":
                self.pos += 1
                second = self._parse_address()
                if second is None:
                    return self._fail("Expected an A1 address after ':'")
            self.sheet_refs.add(self.current_sheet)
            return True

        # A token shaped like an address but outside Excel's bounds is an
        # invalid reference, not a defined name.
        if self._looks_like_address():
            return self._fail("Cell reference is outside the worksheet bounds")

        self.pos = start
        identifier = self._parse_identifier()
        if identifier is not None and _is_defined_name(identifier):
            self._skip_spaces()
            if self._peek() == "(":
                return self._parse_function(identifier)
            self.defined_names.add(identifier.lower())
            return True

        return self._fail("Invalid formula token")

    def _looks_like_address(self):
        """Return True if the current token has A1 address shape (any bounds)."""
        index = self.pos
        if index >= self.length:
            return False
        if self.text[index] == "$":
            index += 1
        col_start = index
        while index < self.length and self.text[index].isalpha():
            index += 1
        if index == col_start:
            return False
        if index < self.length and self.text[index] == "$":
            index += 1
        row_start = index
        while index < self.length and self.text[index].isdigit():
            index += 1
        return index > row_start

    def _parse_function(self, name):
        upper = name.upper()
        # The caller has already verified that "(" follows the name.
        self.pos += 1  # Consume "(".
        if upper not in _ALLOWED_FUNCTIONS:
            return self._fail(f"Function '{name}' is not allowed")
        self._skip_spaces()
        if not self._parse_expression():
            return False
        while self.error is None and self._peek() == ",":
            self.pos += 1
            self._skip_spaces()
            if not self._parse_expression():
                return False
        self._skip_spaces()
        if self._peek() != ")":
            return self._fail(f"Missing ')' for {upper}()")
        self.pos += 1
        return True

    def _record_sheet(self, sheet_name):
        # Resolve the referenced sheet case-insensitively against the groups
        # that were built from the actual workbook sheet names.
        group = self.group_of_sheet.get(sheet_name.lower())
        if group is None:
            self._fail(
                f"Formula references sheet '{sheet_name}' which is not part "
                f"of any formula group"
            )
            return
        current_group = self.group_of_sheet.get(self.current_sheet.lower())
        if group != current_group:
            self._fail(
                f"Formula references sheet '{sheet_name}' from a different "
                f"formula group"
            )
            return
        self.sheet_refs.add(sheet_name)


def normalize_formula(formula):
    """Strip a leading "=" and array formula braces like XlsxWriter does."""
    if not isinstance(formula, str):
        return formula
    if formula.startswith("{") and formula.endswith("}"):
        formula = formula[1:-1]
    if formula.startswith("="):
        formula = formula[1:]
    return formula


def parse_formula(formula, current_sheet, group_of_sheet, formula_kind,
                  location):
    """Parse *formula* and return ``(sheet_refs, defined_names, error)``."""
    parser = _FormulaParser(
        normalize_formula(formula),
        current_sheet,
        group_of_sheet,
        formula_kind,
        location,
    )
    parser.parse()
    return parser.sheet_refs, parser.defined_names, parser.error


class _DefinedNameValueParser:
    """
    Parse the value of a defined name.

    A valid value is a single sheet qualified address or rectangular range,
    e.g. ``"Summary!$A$1"`` or ``"'My Sheet'!B2:C9"``.  The second end of a
    range must not repeat the sheet name.
    """

    def __init__(self, text):
        self.text = text
        self.pos = 0
        self.length = len(text)
        self.sheet_name = None
        self.error = None

    def parse(self):
        if not self.text:
            self.error = "Defined name value is empty"
            return self

        # The sheet prefix is mandatory for a defined name value.
        sheet_name = self._parse_sheet_prefix()
        if sheet_name is None:
            self.error = (
                "Defined name value must be a sheet qualified address or "
                f"range: '{self.text}'"
            )
            return self
        self.sheet_name = sheet_name

        if self._parse_address() is None:
            self.error = (
                "Expected an A1 address after the sheet name in defined "
                f"name value: '{self.text}'"
            )
            return self

        if self.pos < self.length and self.text[self.pos] == ":":
            self.pos += 1
            if self._parse_address() is None:
                self.error = (
                    "Expected an A1 address after ':' in defined name "
                    f"value: '{self.text}'"
                )
                return self

        if self.pos != self.length:
            self.error = (
                "Defined name value must contain only a sheet qualified "
                f"address or range: '{self.text}'"
            )
        return self

    def _parse_sheet_prefix(self):
        if self.pos >= self.length:
            return None
        if self.text[self.pos] == "'":
            start = self.pos + 1
            index = start
            chars = []
            while index < self.length:
                char = self.text[index]
                if char == "'":
                    if (
                        index + 1 < self.length
                        and self.text[index + 1] == "'"
                    ):
                        chars.append(self.text[start:index])
                        chars.append("'")
                        index += 2
                        start = index
                        continue
                    chars.append(self.text[start:index])
                    name = "".join(chars)
                    if (
                        index + 1 >= self.length
                        or self.text[index + 1] != "!"
                    ):
                        return None
                    self.pos = index + 2
                    return name
                index += 1
            return None

        index = self.pos
        while index < self.length and (
            self.text[index].isalnum() or self.text[index] in "_."
        ):
            index += 1
        if (
            index > self.pos
            and index < self.length
            and self.text[index] == "!"
        ):
            name = self.text[self.pos:index]
            self.pos = index + 1
            return name
        return None

    def _parse_address(self):
        start = self.pos
        if self.pos < self.length and self.text[self.pos] == "$":
            self.pos += 1
        col_start = self.pos
        while self.pos < self.length and self.text[self.pos].isalpha():
            self.pos += 1
        col_letters = self.text[col_start:self.pos]
        if not col_letters or _column_index(col_letters) is None:
            self.pos = start
            return None
        if self.pos < self.length and self.text[self.pos] == "$":
            self.pos += 1
        row_start = self.pos
        while self.pos < self.length and self.text[self.pos].isdigit():
            self.pos += 1
        if self.pos == row_start:
            self.pos = start
            return None
        row_number = int(self.text[row_start:self.pos])
        if (
            _column_index(col_letters) > _MAX_COL_INDEX
            or not 1 <= row_number <= _MAX_ROW
        ):
            self.pos = start
            return None
        return self.text[start:self.pos]


def parse_defined_name_value(formula):
    """Return ``(sheet_name, error)`` for a defined name definition value."""
    text = formula.strip()
    if text.startswith("="):
        text = text.lstrip("=")
    parser = _DefinedNameValueParser(text).parse()
    return parser.sheet_name, parser.error


def parse_formula_groups_config(config):
    """
    Validate the shape of the ``formula_groups`` option.

    Returns ``(group_of_sheet, errors)`` where *group_of_sheet* maps a lower
    cased sheet name to its group index.  Structural problems are returned as
    human readable error strings instead of being raised so that all errors
    can be reported together at ``close()`` time.
    """
    group_of_sheet = {}
    errors = []

    if not isinstance(config, tuple) or len(config) == 0:
        errors.append(
            "The 'formula_groups' option must be a non-empty tuple of groups"
        )
        return group_of_sheet, errors

    for group_index, group in enumerate(config):
        if not isinstance(group, tuple) or len(group) == 0:
            errors.append(
                f"Formula group at index {group_index} must be a non-empty "
                "tuple of worksheet names"
            )
            continue
        for member in group:
            if not isinstance(member, str) or not member:
                errors.append(
                    f"Formula group at index {group_index} contains an "
                    "empty or non-string worksheet name"
                )
                continue
            key = member.lower()
            if key in group_of_sheet:
                errors.append(
                    f"Worksheet '{member}' appears in more than one "
                    "formula group"
                )
                continue
            group_of_sheet[key] = group_index

    return group_of_sheet, errors


class _SheetFormulaSummary:
    """
    Compact per-sheet formula bookkeeping.

    In ``constant_memory`` mode rows are flushed as soon as the next row is
    written, so only aggregated information is retained here.  Parsing each
    formula once while its text is available keeps the peak memory use flat
    regardless of how many rows are written.
    """

    __slots__ = (
        "sheet_name",
        "sheet_refs",
        "defined_names",
        "first_error",
        "error_count",
        "formula_count",
    )

    def __init__(self, sheet_name):
        self.sheet_name = sheet_name
        self.sheet_refs = set()
        self.defined_names = set()
        self.first_error = None
        self.error_count = 0
        self.formula_count = 0

    def record(self, formula, formula_kind, location, group_of_sheet):
        self.formula_count += 1
        refs, names, error = parse_formula(
            formula,
            self.sheet_name,
            group_of_sheet,
            formula_kind,
            location,
        )
        if error is not None:
            self.error_count += 1
            if self.first_error is None:
                self.first_error = error
        else:
            self.sheet_refs.update(refs)
            self.defined_names.update(names)
