# LP Solver and Sensitivity Analysis for LibreOffice Calc

A Python macro for LibreOffice Calc that solves linear programming (LP) problems and generates a sensitivity report — similar to the Solver add-in in Microsoft Excel.

## Features

- Solve LP problems (minimise or maximise) directly from your spreadsheet
- Supports `<=`, `>=`, and `=` constraints
- Optional non-negativity constraint on decision variables
- Automatically installs [scipy](https://scipy.org/) if not present
- Generates a **sensitivity report** with:
  - Reduced costs and allowable objective coefficient ranges (per decision variable)
  - Shadow prices and allowable RHS ranges (per constraint)
- Remembers your last inputs between sessions

The LP coefficients are extracted automatically by finite differences — the macro perturbs each decision variable and observes the change in the objective and constraint cells. You never have to write out the equations manually; you only need a linear spreadsheet model.

## Installation (Linux Debian)

1. Make sure Python is available for LibreOffice:
   ```
   sudo apt install libreoffice-script-provider-python
   ```
2. Make sure scipy is available for Python
   ```
   sudo apt install python3-scipy
   ```

3. Copy `LP_and_sensitivity_report.py` to:
   ```
   ~/.config/libreoffice/4/user/Scripts/python/
   ```
   If there is no folder `Scripts` and `Scripts/python` inside `~/.config/libreoffice/4/user/`, you can create these by using `mkdir`.

4. Open LibreOffice Calc and run the macro via **Tools → Macros → Run Macro → My Macros → LP_and_sensitivity_report → solve_and_report**.

5. *(Optional)* Bind it to a keyboard shortcut: **Tools → Customise → Keyboard**, then under **Category** select **Application Macros → My Macros → LP_and_sensitivity_report → solve_and_report**.

## Usage

1. Set up your spreadsheet with formula cells for the objective and constraints. Decision variables must be a continuous range in the spreadshet, for example `B2:B5`. Objective function cell and restriction formula cells are given one by one to the solver and can be organized however you want in the spreadsheet.

2. Run the macro. A dialog will appear:

   | Field | Description |
   |---|---|
   | **Decision variables** | Cell range to optimise, e.g. `B2:B5` |
   | **Objective cell** | Single formula cell to minimise or maximise, e.g. `B10` |
   | **Direction** | `MIN` or `MAX` |
   | **Constraints** | One per line in the form `CELL OP VALUE`, e.g. `B7 <= 100` |
   | **Variables non-negative** | Tick to enforce all decision variables ≥ 0 |
   | **Sensitivity report cell** | Top-left cell for the output table, e.g. `D1` (optional) |

3. Click **Solve**. The optimal values are written back to the decision variable cells, and the sensitivity report is written starting at the report cell you specified.

### Sensitivity report output

**Variable sensitivity table** (one row per decision variable):

| Column | Description |
|---|---|
| Cell | Cell address |
| Final Value | Optimal value |
| Reduced Cost | How much the objective coefficient must improve before the variable enters the solution (0 for basic variables) |
| Obj. Coefficient | Coefficient of this variable in the objective function |
| Allowable Increase | Max increase in objective coefficient without changing the optimal basis |
| Allowable Decrease | Max decrease in objective coefficient without changing the optimal basis |

**Constraint sensitivity table** (one row per constraint):

| Column | Description |
|---|---|
| Constraint | Constraint label, e.g. `B7 <= 100` |
| Final Value | Constraint cell value at the optimum |
| Shadow Price | Change in optimal objective per unit increase in the RHS |
| Constraint RHS | Right-hand side value |
| Allowable Increase | Max RHS increase without changing the optimal basis |
| Allowable Decrease | Max RHS decrease without changing the optimal basis |

A value of `1E+30` means the range is unbounded in that direction.

## Requirements

- LibreOffice (tested on LibreOffice 7+)
- Python 3 (bundled with LibreOffice on most platforms)
- [scipy](https://scipy.org/)

## License

Apache License 2.0 — see [LICENSE](LICENSE).
