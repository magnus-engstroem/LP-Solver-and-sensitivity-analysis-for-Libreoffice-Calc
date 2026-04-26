# LP-solver-and-sensitivity-analysis-for-Libreoffice-calc

LP solver similar to the one found in Microsoft excel, implemented as a Python macro in Libreoffice calc. Capable of generating a sensitivity report

### Installation (Linux)

1. Make sure Python is available in Libreoffice:
    `sudo apt install libreoffice-script-provider-python `
2. Download `LP_and_sensitivity_report.py` and put it in `~/.config/libreoffice/4/user/Scripts/python/`
3. The solver can now be accessed in a Libreoffice calc spreadsheet by selecting Tools > Macros > Run Macro > My Macros > LP_and_sensitivity_report
4. (optional) Attach the solver to a keyboard shortcut by selecting Tools > Customise and select Keyboard. In the Category menu select Application Macros > My Macros > LP_and_sensitivity_report and assign it to a keyboard shortcut