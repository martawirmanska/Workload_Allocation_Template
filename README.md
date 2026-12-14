# Workload Allocation Template
An Excel VBA-based automation template designed to distribute task workloads among team members based on defined targets, categories, and ownership rules. 

## Features
* **Automated Workbook Setup**: Automatically creates and formats three essential sheets ('START', 'Workload', and 'Team') if they do not exist.
* **Automated Workbook Save**: Prompts users to select a directory to save the workbook as a Macro-Enabled Binary Workbook ('.xlsb').
* **Allocation Logic**:
  * Based on FIFO (First-In, First-Out) sorting by Date.
  * Allocates lines based on primary ('1') and secondary ('2') ownership classification.
  * Option to group by 'ForeignID' (ensuring all lines related to each 'ForeignID' are assigned to the same owner).
  * Option to accumulate allocation or reduce targets by lines already assigned.
  * If a team member was unable to receive their full target, the macro adds dummy ‘unallocated’ rows to the workload dataset to reflect the incomplete target.
* **Interactive Interface**: Generates an execution button and uses data validation lists referencing dynamic headers.
* **Auto-Generated Summary**: Creates a dynamic Pivot Table summary displaying task allocations by Category, Owner, and Date on a dedicated 'Summary' sheet.

---

## Sheet Structure

The macro sets up the following worksheet structure:

1. **'START' Sheet**: The control panel containing instructions, header-mapping dropdown lists (mapped to the column headers in the 'Workload' sheet), and the 'Allocation' execution button.
2. **'Workload' Sheet**: Contains the dataset with lines to be allocated (requires column headers: LineID, Date, Category and Allocation, optional: ForeignID and Status).
3. **'Team' Sheet**: Contains the team matrix, with team members' names, their individual targets, and their primary ('1') or secondary ('2') ownership classification for each category.
4. **'Summary' Sheet**: Automatically generated after allocation to display a pivot summary.

---

## How to Install and Run

### 1. Download the Excel file
Download the Workload_Allocation_Template.xlsb file.

### 2. Importing the Code Manually
Alternatively:
1. Download the Workload_Allocation_Template.bas file.
2. Open Excel and click 'Alt + F11' to open the Visual Basic Editor.
3. Click **File > Import File...** (or click 'Ctrl + M').
4. Select and import the 'WorkloadAllocation.bas' file.

### 3. Execution
1. Open the workbook and select the 'START' sheet.
2. If you imported the .bas file, run the 'SetupWorkbook' macro to generate the required sheets and template formatting.
3. Populate your workload data in the 'Workload' sheet and team parameters in the 'Team' sheet.
4. Map your column headers on the 'START' sheet using the dropdown lists.
5. Click the **Allocation** button to run the allocation algorithm.
