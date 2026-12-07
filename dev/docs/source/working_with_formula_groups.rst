.. _formula_groups:

Formula Group Isolation
=======================

Some workbooks pack several independent sets of calculation tables into one
file.  The ``formula_groups`` :class:`Workbook` constructor option enforces
that a formula written by one group of worksheets can only ever read data
from the worksheets in that same group.

Enabling the option
-------------------

Pass a tuple of groups to the :class:`Workbook` constructor.  Each group is
itself a non-empty tuple of worksheet names::

    import xlsxwriter

    workbook = xlsxwriter.Workbook(
        'groups.xlsx',
        {'formula_groups': (('Summary', 'Inputs'), ('Internal',))},
    )

    summary = workbook.add_worksheet('Summary')
    inputs = workbook.add_worksheet('Inputs')
    internal = workbook.add_worksheet('Internal')

The configuration rules are:

* The option is a non-empty tuple and every group is a non-empty tuple.
* Group members are non-empty worksheet name strings.
* Worksheet names are matched case insensitively.
* A worksheet can appear in at most one group.
* Every listed worksheet must have been added as a normal worksheet (a chart
  sheet does not count) by the time :func:`close()` is called.

Worksheets that are not listed in any group are not validated, and a workbook
created without the option behaves exactly as the default workbook.

What a formula may contain
--------------------------

Every ordinary, array and dynamic array formula finally written by a listed
worksheet is checked at :func:`close()` time.  The restricted grammar allows:

* Decimal integers.
* A1 cell addresses and rectangular ranges, with optional ``$`` markers.
* Defined names.
* The ``+``, ``-``, ``*`` and ``/`` operators and parentheses.
* The ``SUM``, ``MIN`` and ``MAX`` functions with comma separated arguments.

Function names and column letters are case insensitive.  An address without a
sheet name refers to the worksheet the formula lives on.  The end address of a
range cannot carry its own sheet name; it inherits the sheet of the range
start.  Sheet names may be wrapped in single quotes, and a literal single
quote inside a quoted name is doubled::

    summary.write_formula(0, 0, '=B1 + Inputs!A1 * SUM(A1:B2)')
    summary.write_array_formula(1, 0, 1, 1, '{=SUM(Inputs!A1:A3)}')
    summary.write_formula(2, 0, "='My Data'!B2")

A formula may only reference worksheets that belong to its own group.  A
reference to a worksheet in another group, or to a worksheet that is not part
of any group, makes :func:`close()` raise a ``ValueError``::

    # Summary and Inputs are one group; Internal is another one.
    summary.write_formula(3, 0, '=Internal!A1')  # ValueError at close()

Defined names
-------------

Define names with :func:`define_name`, either workbook-global or
worksheet-local using the ``"Sheet!name"`` form.  Name matching is case
insensitive::

    workbook.define_name('rate', '=Inputs!$B$1')
    workbook.define_name('Summary!local_rate', '=Inputs!B2')

When a formula uses a name, XlsxWriter looks in the current worksheet's local
scope first and then in the workbook-global scope.  The scope that matches
must contain exactly one definition of that name.  The definition's value
must be a sheet qualified cell or range (a bare ``=A1`` or a constant such as
``=123`` is rejected), and the sheet it points to must be in the same group as
the formula's worksheet.

The definitions that exist when :func:`close()` runs are the ones used.  In
``constant_memory`` mode a name may therefore be added after the final row has
been written and flushed::

    for row in range(100000):
        summary.write_formula(row, 0, '=B%d' % (row + 1))

    # Added after the last row; still taken into account at close().
    workbook.define_name('late_name', '=Inputs!A1')

Overwritten formulas
--------------------

Only the cells that are finally written are checked.  If a formula is written
to a cell and then replaced by another value before :func:`close()`, the
replaced formula is never examined::

    summary.write_formula(0, 0, '=Internal!A1')
    summary.write_number(0, 0, 5)  # The formula above is overwritten.

Errors and the target file
--------------------------

Any violation - an invalid configuration, a formula outside the grammar or the
group, or an invalid defined name - causes :func:`close()` to raise
``ValueError``.  Validation runs before the target ``.xlsx`` file is opened,
so an existing target file is preserved byte for byte and a target that did
not exist is never created.

Use with ``constant_memory``
----------------------------

The option works together with ``constant_memory``.  Formula strings are
parsed while each row is flushed, so only compact bookkeeping - not the
formula text - is retained.  Writing ``=B1`` through ``=B100000`` down column
A of a grouped worksheet keeps the traced Python peak memory well below
12 MiB::

    workbook = xlsxwriter.Workbook(
        'large.xlsx',
        {
            'constant_memory': True,
            'formula_groups': (('Summary', 'Inputs'),),
        },
    )
