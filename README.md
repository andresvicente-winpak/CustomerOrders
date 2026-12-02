# OIS100 order loader

Start the menu from this directory:

```powershell
python .\OIS100A_load.py
```

At startup, browse to the folder and select the OIS100 `.xlsx` workbook to process. Its folder becomes the working directory for new output files. Cancelling the dialog exits the app. Input dumps, translation tables, transformation rules, and the original template are still read from their existing locations beside the script.

1. **Create output files** runs the existing conversion and creates a revision of `OIS100A_Populated.xlsx` in the selected working directory. The new workbook becomes the selected file for option 2.
2. **Copy temp order numbers** processes the selected workbook shown above the menu. Run the AddBatchHead API first, save its returned `ORNO` values in that workbook, and close Excel before using this option. The app matches each header's original order number in `OFNO` to its returned, rightmost `ORNO`, then replaces matching `ORNO` values in AddBatchHeadChg, AddBatchLine, AddBatchText, and Confirm. It adds any missing Confirm rows for returned orders. Orders without a returned number and unmatched target rows stay unchanged. Values are stored as text, preserving leading zeroes.
3. **Quit** exits the app.

Option 2 can process an existing workbook selected at startup, including after restarting the app. Before replacing the workbook, it saves the original in a `backups` subfolder beside that workbook. Conflicting mappings or missing required sheets stop the operation without saving. If a workbook is locked or an operation fails, the app displays an error and returns to the menu so you can fix the issue and retry.

Run the automated checks with:

```powershell
python -B -m unittest -v test_order_loader
```
