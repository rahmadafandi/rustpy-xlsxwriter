# Writers

[`FastExcel`][rustpy_xlsxwriter.FastExcel] is the builder most code uses. The
functions below it take the same options: every option documented on
[`FastExcel.sheet`][rustpy_xlsxwriter.FastExcel.sheet] is a keyword argument
of [`write_worksheet`][rustpy_xlsxwriter.write_worksheet], and of
[`write_worksheets`][rustpy_xlsxwriter.write_worksheets] as a dict keyed by
sheet name. Their parameter lists are not repeated here; the signature shows
every keyword, and your editor shows each one's description. For a one-line summary of every option, see the
[option cheat sheet](../cheat-sheet.md).

::: rustpy_xlsxwriter.FastExcel
    options:
      docstring_section_style: list
      show_root_full_path: false
      show_labels: false

::: rustpy_xlsxwriter.write_worksheet
    options:
      show_docstring_parameters: false
      show_root_full_path: false
      show_labels: false

::: rustpy_xlsxwriter.write_worksheets
    options:
      show_docstring_parameters: false
      show_root_full_path: false
      show_labels: false

::: rustpy_xlsxwriter.write_csv
    options:
      show_root_full_path: false
      show_labels: false

::: rustpy_xlsxwriter.validate_sheet_name
    options:
      show_root_full_path: false
      show_labels: false
