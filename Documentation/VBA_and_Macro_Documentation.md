# VBA and Macro Automation – Exercise 10

## 1. Objective

VBA macros were added to the Excel workbook to make dashboard navigation and refreshing easier. Buttons were created so that users can perform these actions without manually navigating through the workbook or using the Excel ribbon.

## 2. Tools Used

- Microsoft Excel 
- Visual Basic for Applications (VBA)
- Excel Form Control Buttons

## 3. Macros Created

### Macro 1: RefreshDashboard

**Purpose:** Refreshes and recalculates the workbook so that the dashboard reflects updated data.

**VBA Code:**

```vb
Sub RefreshDashboard()

    Application.ScreenUpdating = False

    Application.CalculateFull
    ThisWorkbook.RefreshAll

    Application.ScreenUpdating = True

    MsgBox "Dashboard refreshed successfully!", vbInformation

End Sub
```

**How it works:**

1. Temporarily turns off screen updating.
2. Recalculates the workbook formulas.
3. Refreshes available workbook data connections.
4. Turns screen updating back on.
5. Displays a confirmation message.

**Button created:** `REFRESH DASHBOARD`

**Location:** Exercise 10 Dashboard.

### Macro 2: GoToDashboard

**Purpose:** Allows users to return to the main dashboard from the Exercise 10 worksheets.

**VBA Code:**

```vb
Sub GoToDashboard()

    Worksheets("Ex 10F - Dashboard").Activate

End Sub
```

**How it works:**

Activates the dashboard worksheet when the assigned button is clicked.

**Button created:** `BACK TO DASHBOARD`

**Location:** Exercise 10 worksheets.

## 4. Button Implementation

| Button | Assigned Macro | Function |
|---|---|---|
| REFRESH DASHBOARD | RefreshDashboard | Recalculates and refreshes the workbook |
| BACK TO DASHBOARD | GoToDashboard | Navigates to the main dashboard |

The buttons were assigned to their respective macros using Excel's Assign Macro option.

## 5. Testing and Results

- The Refresh Dashboard macro was tested successfully.
- The Go To Dashboard macro was tested successfully.
- The dashboard refresh button and navigation buttons were added to the workbook.
- Navigation buttons were provided across the Exercise 10 worksheets for easier movement between analysis sheets and the dashboard.

## 6. Additional Macro Attempt

An additional macro named `ExportDashboardPDF` was written to export the dashboard as a landscape PDF named `Retail_Data_Analyst_Dashboard.pdf`.

However, testing produced Run-time Error 9 because the worksheet reference did not match the actual worksheet name. This functionality was not confirmed as working and is therefore not included among the completed automation features.

## 7. Outcome

VBA automation improved the usability of the Excel project by providing direct dashboard navigation and a refresh function. The buttons reduced the need for manual navigation and made the final dashboard easier to use.

**Note:** Power Pivot and DAX were not used in this project.
