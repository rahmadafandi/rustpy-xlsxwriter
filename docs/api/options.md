# Option types

The shapes the dict-valued options accept. They are `TypedDict`s, so a type
checker flags a misspelt key; at runtime a plain `dict` is all you pass.

::: rustpy_xlsxwriter
    options:
      show_root_heading: false
      show_root_toc_entry: false
      members:
        - TableOptions
        - Cells
        - CellSpec
        - Charts
        - Chart
        - ChartSeries
        - ChartTrendline
        - ChartErrorBars
        - Chartsheet
        - ConditionalFormats
        - ConditionalRule
        - DataValidations
        - DataValidation
        - FilterSpec
        - FilterRule
        - PageSetup
        - Margins
        - SheetView
        - Protection
        - Outline
        - OutlineRowGroup
        - OutlineColumnGroup
        - Notes
        - Note
        - Images
        - Image
        - Textboxes
        - Textbox
        - Buttons
        - Button
        - Sparklines
        - Sparkline
        - DocProperties
