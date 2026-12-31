# MS Excel & MS Access Practical Exam -- Questions and Step-by-Step Solutions

This guide covers all 10 practical question sets from the supplied
question paper. Each set contains an Excel task and an MS Access task.

> **Note:** Sample names and figures are provided for practice where the
> question paper does not specify data. Use the same method with any
> data given by the examiner. The steps are for Microsoft Excel and
> Microsoft Access desktop editions; menu wording may vary slightly by
> version.

## Contents

1.  Employee salary worksheet; sports team table
2.  Student marks, sum and percentage; Access form and report
3.  Student total, maximum and minimum; Access sort and filter
4.  Student total and result; Access queries
5.  Household expenses pie chart; Access import and export
6.  Wheat production column/bar chart; Access sort and filter
7.  Yearly sales line chart; sports team table
8.  Statistical functions: SUM, MEAN and MEDIAN; Access form and report
9.  Statistical functions: SUM, MEAN, MODE and standard deviation;
    Access form and report
10. Financial functions: NPV and IRR; sports team table

------------------------------------------------------------------------

# Question 1

## 1A. Create an employee worksheet and calculate DA at 125%, HRA at 24%, PF at 12%, Gross Salary and Net Pay

### Step 1 -- Create the worksheet

1.  Open Microsoft Excel.
2.  Select **Blank Workbook**.
3.  Rename the worksheet to `Employee Salary`.
4.  Enter these headings in row 1:

  Cell   Heading
  ------ ---------------
  A1     Employee ID
  B1     Employee Name
  C1     Basic Salary
  D1     DA
  E1     HRA
  F1     PF
  G1     Gross Salary
  H1     Net Pay

### Step 2 -- Enter sample employee data

    Employee ID Employee Name     Basic Salary
  ------------- --------------- --------------
            101 Rahul                    20000
            102 Suresh                   25000
            103 Priya                    30000
            104 Kiran                    18000
            105 Anil                     22000

### Step 3 -- Enter formulas

Assuming the first employee is in row 2:

  Cell   Calculation                       Formula
  ------ --------------------------------- -------------
  D2     DA = 125% of Basic Salary         `=C2*125%`
  E2     HRA = 24% of Basic Salary         `=C2*24%`
  F2     PF = 12% of Basic Salary          `=C2*12%`
  G2     Gross Salary = Basic + DA + HRA   `=C2+D2+E2`
  H2     Net Pay = Gross Salary − PF       `=G2-F2`

1.  Enter each formula in its specified cell.
2.  Select D2:H2.
3.  Drag the fill handle down to row 6 to copy the formulas for all
    employees.

**Assumption:** DA, HRA and PF are each calculated on Basic Salary.
Gross Salary is Basic Salary + DA + HRA, and Net Pay is Gross Salary −
PF. If the examiner specifies a different basis or includes other
deductions, follow that instruction.

### Expected results

  Employee     Basic Salary       DA     HRA      PF   Gross Salary   Net Pay
  ---------- -------------- -------- ------- ------- -------------- ---------
  Rahul              20,000   25,000   4,800   2,400         49,800    47,400
  Suresh             25,000   31,250   6,000   3,000         62,250    59,250
  Priya              30,000   37,500   7,200   3,600         74,700    71,100
  Kiran              18,000   22,500   4,320   2,160         44,820    42,660
  Anil               22,000   27,500   5,280   2,640         54,780    52,140

### Step 4 -- Format and save

1.  Select the heading row and apply **Bold**.
2.  Select the data range and apply **All Borders**.
3.  Use **AutoFit Column Width**.
4.  Format salary columns as Number or Currency.
5.  Save as `Employee_Salary.xlsx`.

## 1B. Create a table representing a sports team using Access

### Step 1 -- Create a database

1.  Open Microsoft Access.
2.  Select **Blank Database**.
3.  Enter the file name `SportsTeam.accdb`.
4.  Click **Create**.

### Step 2 -- Create the table in Design View

1.  Select **Create → Table Design**.
2.  Enter the following fields:

  Field Name     Data Type
  -------------- ------------
  PlayerID       AutoNumber
  PlayerName     Short Text
  Age            Number
  Gender         Short Text
  Sport          Short Text
  JerseyNumber   Number
  TeamName       Short Text

3.  Select the `PlayerID` row and click **Primary Key**.
4.  Press `Ctrl + S` and save the table as `Sports`.

### Step 3 -- Enter records

1.  Change to **Datasheet View**.
2.  Enter sample records:

  PlayerName     Age Gender   Sport         JerseyNumber TeamName
  ------------ ----- -------- ----------- -------------- ----------
  Rahul           21 Male     Cricket                 10 Tigers
  Priya           20 Female   Badminton               12 Eagles
  Kiran           22 Male     Football                 7 Tigers
  Anil            21 Male     Cricket                 15 Lions
  Sneha           19 Female   Tennis                   5 Eagles

3.  Save the table.

------------------------------------------------------------------------

# Question 2

## 2A. Create a student marks list worksheet and calculate Sum and Percentage

### Step 1 -- Create headings

Open Excel and create a blank workbook. Enter these headings:

  Column   Heading
  -------- --------------
  A        Roll No
  B        Student Name
  C        English
  D        Maths
  E        Science
  F        Social
  G        Computer
  H        Total
  I        Percentage

### Step 2 -- Enter sample marks

  ---------------------------------------------------------------------------
     Roll No Student      English      Maths    Science     Social   Computer
             Name                                                  
  ---------- --------- ---------- ---------- ---------- ---------- ----------
           1 Rahul             80         90         85         75         95

           2 Priya             75         85         90         80         88

           3 Kiran             65         70         75         80         85

           4 Anil              90         95         92         88         91
  ---------------------------------------------------------------------------

Assume each subject is out of 100, so maximum marks are 500.

### Step 3 -- Calculate Total

In H2 enter:

``` excel
=SUM(C2:G2)
```

### Step 4 -- Calculate Percentage

In I2 enter:

``` excel
=H2/500*100
```

Alternatively, use `=H2/500` and format the cell as Percentage. Do not
multiply by 100 if you use Percentage formatting, or the displayed
percentage will be 100 times too large.

### Step 5 -- Copy the formulas

Drag the fill handle from H2 and I2 down to row 5.

### Expected output

  Student     Total   Percentage
  --------- ------- ------------
  Rahul         425          85%
  Priya         418        83.6%
  Kiran         375          75%
  Anil          456        91.2%

Save as `Student_Marks_Sum_Percentage.xlsx`.

## 2B. Create a table using Forms and generate Reports in Access

### Step 1 -- Create a database and table

1.  Open Access → **Blank Database**.
2.  Name it `StudentDB.accdb`.
3.  Select **Create → Table Design**.
4.  Enter:

  Field Name    Data Type
  ------------- ------------
  StudentID     AutoNumber
  StudentName   Short Text
  RollNo        Number
  Class         Short Text
  English       Number
  Maths         Number
  Science       Number
  Total         Number

5.  Set `StudentID` as the Primary Key.
6.  Save the table as `Student`.

### Step 2 -- Create a form

1.  In the Navigation Pane, select the `Student` table.
2.  Select **Create → Form**.
3.  Access automatically creates a form using the table fields.
4.  Save the form as `StudentForm`.
5.  Open the form in Form View and enter student details.

### Step 3 -- Generate a report

1.  Select the `Student` table in the Navigation Pane.
2.  Select **Create → Report**.
3.  Access creates a report containing the table fields.
4.  Save it as `StudentReport`.
5.  Open the report in **Print Preview** to inspect it.
6.  If needed, use **External Data → PDF or XPS** to export the report
    as a PDF.

------------------------------------------------------------------------

# Question 3

## 3A. Create a student marks list worksheet and calculate Total, Maximum and Minimum Marks

Use the same student data as Question 2A.

### Step 1 -- Calculate Total Marks

In H2 enter:

``` excel
=SUM(C2:G2)
```

### Step 2 -- Calculate Maximum Marks for each student

In J1 enter `Maximum Marks`. In J2 enter:

``` excel
=MAX(C2:G2)
```

### Step 3 -- Calculate Minimum Marks for each student

In K1 enter `Minimum Marks`. In K2 enter:

``` excel
=MIN(C2:G2)
```

Copy the formulas down for all students.

### Example for Rahul

-   Total = 425
-   Maximum subject mark = 95
-   Minimum subject mark = 75

**Important:** `MAX(C2:G2)` and `MIN(C2:G2)` find the highest and lowest
subject marks for each student. If the examiner asks for the highest or
lowest mark across the entire class, use `=MAX(C2:G5)` and `=MIN(C2:G5)`
instead.

## 3B. Demonstrate Sort and Filter options in Access

Use the `Sports` table in `SportsTeam.accdb`.

### Sorting records

**Ascending order:**

1.  Open the `Sports` table in Datasheet View.
2.  Click any cell in the `PlayerName` column.
3.  Select **Home → Sort Ascending**.
4.  The names are displayed alphabetically.

**Descending order:**

1.  Click the `PlayerName` column.
2.  Select **Home → Sort Descending**.
3.  The names are displayed in reverse alphabetical order.

### Filtering records by Sport

1.  Click the dropdown arrow in the `Sport` column.
2.  Clear **Select All**, if necessary.
3.  Select `Cricket`.
4.  Click **OK**.
5.  Only records for cricket players are displayed.

### Filtering by Age

1.  Click the dropdown arrow in the `Age` column.
2.  Select **Number Filters → Greater Than**.
3.  Enter `20`.
4.  Click **OK**.
5.  Only players whose age is greater than 20 are displayed.

### Remove the filter

Select **Home → Toggle Filter** to remove or reapply the filter. You can
also use **Advanced → Clear All Filters** where available.

**Difference:** Sorting changes the order of records. Filtering
temporarily displays only records that match a condition.

------------------------------------------------------------------------

# Question 4

## 4A. Create a student marks list worksheet and calculate Total Marks and Result

Use the same student marks data as Question 2A.

### Step 1 -- Create columns

Use columns A to G for Roll No, Student Name and the five subjects. Add:

-   H1: `Total`
-   I1: `Result`

### Step 2 -- Calculate Total

In H2 enter:

``` excel
=SUM(C2:G2)
```

### Step 3 -- Calculate Result

Assume the pass mark is 35 in every subject. In I2 enter:

``` excel
=IF(MIN(C2:G2)>=35,"PASS","FAIL")
```

This formula returns PASS only when every subject mark is at least 35.
If the examiner gives a different pass mark, replace `35` with that
value.

### Step 4 -- Copy formulas

Drag the formulas in H2 and I2 down for all students.

### Example

  Student     Total Result
  --------- ------- --------
  Rahul         425 PASS
  Priya         418 PASS
  Kiran         375 PASS
  Anil          456 PASS

Save as `Student_Marks_Result.xlsx`.

## 4B. Illustrate the operation of Queries in Access

A query retrieves records from one or more tables according to specified
criteria.

### Step 1 -- Open Query Design

1.  Open `SportsTeam.accdb`.
2.  Select **Create → Query Design**.
3.  In the Show Table/Add Tables window, add the `Sports` table.
4.  Close the Add Tables window.

### Step 2 -- Add fields

Double-click these fields in the table list:

-   PlayerName
-   Age
-   Sport
-   TeamName

The fields appear in the design grid at the bottom.

### Step 3 -- Enter criteria

In the `Sport` column, under the **Criteria** row, enter:

``` text
"Cricket"
```

### Step 4 -- Run the query

1.  Click **Run** (the red exclamation mark `!`) on the Query Design
    ribbon.
2.  Access displays only cricket player records.

### Step 5 -- Save the query

1.  Press `Ctrl + S`.
2.  Name the query `CricketPlayers`.

### Other useful criteria

  Requirement              Criteria
  ------------------------ ---------------------
  Age greater than 20      `>20`
  Age equal to 21          `21`
  Sport is Cricket         `"Cricket"`
  Age from 19 through 22   `Between 19 And 22`
  Name begins with R       `Like "R*"`

------------------------------------------------------------------------

# Question 5

## 5A. Design a pie chart for the information of household expenses in a month

### Step 1 -- Enter the expense data

Open Excel and enter:

  Expense Category     Amount (₹)
  ------------------ ------------
  Rent                       8000
  Food                       5000
  Electricity                1500
  Transport                  2000
  Education                  3000
  Medical                    1000
  Others                     1500

### Step 2 -- Select the data

Select cells `A1:B8`, including the headings.

### Step 3 -- Insert a pie chart

1.  Select the **Insert** tab.
2.  Select **Insert Pie or Doughnut Chart**.
3.  Choose **2-D Pie**.

### Step 4 -- Add chart title and labels

1.  Click the chart title and enter `Monthly Household Expenses`.
2.  Select the chart.
3.  Click the **Chart Elements (+)** button, or use **Chart Design → Add
    Chart Element**.
4.  Enable **Data Labels**.
5.  Use **Format Data Labels** to display values or percentages.
6.  Keep the legend visible so each slice can be identified.

### Step 5 -- Save

Save the workbook as `Household_Expenses_Pie_Chart.xlsx`.

## 5B. Demonstrate Import and Export of Data in Access

### Import data from Excel into Access

1.  Open Access and create or open a database, for example
    `ImportExport.accdb`.
2.  Select **External Data**.
3.  Select **New Data Source → From File → Excel**. In some versions,
    the Excel button appears directly on the External Data tab.
4.  Browse and select the Excel workbook.
5.  Choose **Import the source data into a new table in the current
    database**.
6.  Click **OK**.
7.  In the Import Spreadsheet Wizard, select the worksheet to import.
8.  Tick **First Row Contains Column Headings** if the first row
    contains field names.
9.  Review the fields and data types.
10. Choose a primary-key option, if prompted.
11. Enter a table name and click **Finish**.
12. Save the import steps if you want to repeat the import later.

### Export data from Access to Excel

1.  In the Navigation Pane, select the table to export.
2.  Select **External Data → Excel**.
3.  Enter the destination file name and path.
4.  Choose whether to export data with formatting and layout, if
    required.
5.  Click **OK**.
6.  Open the resulting Excel workbook and verify the records.

------------------------------------------------------------------------

# Question 6

## 6A. Design a Bar/Column Chart showing wheat production by three companies over five successive years

### Step 1 -- Enter data

Open Excel and enter:

    Year   Company A   Company B   Company C
  ------ ----------- ----------- -----------
    2021         100         120          90
    2022         120         140         110
    2023         150         160         130
    2024         170         180         150
    2025         200         210         180

Assume the production values are in tonnes. These are practice figures.

### Step 2 -- Select the data

Select cells `A1:D6`.

### Step 3 -- Insert a clustered column chart

1.  Select **Insert**.
2.  Select **Insert Column or Bar Chart**.
3.  Choose **2-D Column → Clustered Column**.

To make a horizontal bar chart instead, choose **2-D Bar → Clustered
Bar**.

### Step 4 -- Add chart elements

-   Chart Title: `Wheat Production by Three Companies`
-   Horizontal Axis: `Year`
-   Vertical Axis: `Production (Tonnes)`
-   Legend: Company A, Company B and Company C

Use **Chart Design → Add Chart Element** or the Chart Elements (+)
button to add titles and labels.

### Step 5 -- Save

Save as `Wheat_Production_Chart.xlsx`.

## 6B. Demonstrate Sort and Filter options in Access

Use the `Sports` table in `SportsTeam.accdb`.

### Sort

1.  Open the `Sports` table in Datasheet View.
2.  Select a cell in `PlayerName`.
3.  Choose **Home → Sort Ascending**.
4.  Repeat with **Sort Descending** to show the reverse order.

### Filter

1.  Open the dropdown in the `Sport` column.
2.  Select only `Football`.
3.  Click **OK**.
4.  Access displays only football players.

### Clear the filter

Choose **Home → Toggle Filter** to show all records again.

------------------------------------------------------------------------

# Question 7

## 7A. Draw a line chart representing the yearly sales figures of a company in the last 10 years

### Step 1 -- Enter sales data

Open Excel and enter:

    Year   Sales (₹)
  ------ -----------
    2016      100000
    2017      120000
    2018      115000
    2019      140000
    2020      150000
    2021      170000
    2022      160000
    2023      190000
    2024      210000
    2025      250000

These are sample sales figures.

### Step 2 -- Select data

Select cells `A1:B11`.

### Step 3 -- Insert a line chart

1.  Select **Insert**.
2.  Select **Insert Line or Area Chart**.
3.  Choose **2-D Line** or **Line with Markers**.

### Step 4 -- Add chart elements

-   Chart Title: `Yearly Sales of Company`
-   Horizontal Axis: `Year`
-   Vertical Axis: `Sales (₹)`

Enable Data Labels if required.

### Step 5 -- Save

Save as `Yearly_Sales_Line_Chart.xlsx`.

## 7B. Create a table representing a sports team using Access

### Step 1 -- Create database

1.  Open Access.
2.  Select **Blank Database**.
3.  Enter `SportsTeam.accdb`.
4.  Click **Create**.

If the database from Question 1B already exists, you can reuse it
instead of creating another copy.

### Step 2 -- Create table

1.  Select **Create → Table Design**.
2.  Enter these fields:

  Field Name      Data Type
  --------------- ------------
  PlayerID        AutoNumber
  PlayerName      Short Text
  Age             Number
  Sport           Short Text
  TeamName        Short Text
  JerseyNumber    Number
  ContactNumber   Short Text

3.  Set `PlayerID` as the Primary Key.
4.  Save the table as `Sports`.

### Step 3 -- Enter records

Switch to Datasheet View and enter at least five player records. Save
the table.

**Note:** ContactNumber is Short Text because phone numbers may contain
leading zeroes or a `+` sign and are not used for arithmetic.

------------------------------------------------------------------------

# Question 8

## 8A. Calculate statistical functions such as SUM, MEAN and MEDIAN using Excel

### Step 1 -- Enter data

  Student     Marks
  --------- -------
  Rahul          70
  Priya          80
  Kiran          90
  Anil           60
  Sneha         100

Assume marks are in cells `B2:B6`.

### Step 2 -- Calculate SUM

In a result cell, enter:

``` excel
=SUM(B2:B6)
```

Result: `400`

### Step 3 -- Calculate MEAN

In another result cell, enter:

``` excel
=AVERAGE(B2:B6)
```

Result: `80`

In Excel, the `AVERAGE` function calculates the arithmetic mean.

### Step 4 -- Calculate MEDIAN

Enter:

``` excel
=MEDIAN(B2:B6)
```

Result: `80`

The median is the middle value after the values are arranged in order.

### Expected output

  Function   Excel Formula         Result
  ---------- ------------------- --------
  SUM        `=SUM(B2:B6)`            400
  MEAN       `=AVERAGE(B2:B6)`         80
  MEDIAN     `=MEDIAN(B2:B6)`          80

## 8B. Create a table using Forms and generate Reports in Access

### Step 1 -- Create database and table

1.  Open Access and create a Blank Database named `College.accdb`.
2.  Select **Create → Table Design**.
3.  Enter:

  Field Name    Data Type
  ------------- ------------
  StudentID     AutoNumber
  StudentName   Short Text
  RollNo        Number
  Department    Short Text
  Year          Number
  PhoneNumber   Short Text

4.  Set `StudentID` as the Primary Key.
5.  Save the table as `Student`.

### Step 2 -- Create a form

1.  Select the `Student` table in the Navigation Pane.
2.  Select **Create → Form**.
3.  Save the generated form as `StudentForm`.
4.  Open it in Form View and enter at least five student records.

### Step 3 -- Create a report

1.  Select the `Student` table.
2.  Select **Create → Report**.
3.  Save the report as `StudentReport`.
4.  Open Print Preview and check that the fields and records are
    visible.

------------------------------------------------------------------------

# Question 9

## 9A. Calculate statistical functions such as SUM, MEAN, MODE and Standard Deviation using Excel

### Step 1 -- Enter sample data

  Student     Marks
  --------- -------
  Rahul          70
  Priya          80
  Kiran          90
  Anil           80
  Sneha          60
  Ramesh         80

Assume marks are in cells `B2:B7`.

### Step 2 -- Calculate SUM

``` excel
=SUM(B2:B7)
```

Result: `460`

### Step 3 -- Calculate MEAN

``` excel
=AVERAGE(B2:B7)
```

Result: `76.6667` approximately.

### Step 4 -- Calculate MODE

``` excel
=MODE.SNGL(B2:B7)
```

Result: `80`

Mode is the value that occurs most frequently.

### Step 5 -- Calculate Standard Deviation

For sample standard deviation, enter:

``` excel
=STDEV.S(B2:B7)
```

Result: approximately `11.69`.

If the marks represent the entire population, use:

``` excel
=STDEV.P(B2:B7)
```

Result: approximately `10.67`.

### Expected output

  Function                        Formula                 Result
  ------------------------------- --------------------- --------
  SUM                             `=SUM(B2:B7)`              460
  MEAN                            `=AVERAGE(B2:B7)`        76.67
  MODE                            `=MODE.SNGL(B2:B7)`         80
  Sample Standard Deviation       `=STDEV.S(B2:B7)`        11.69
  Population Standard Deviation   `=STDEV.P(B2:B7)`        10.67

### Definitions

-   **SUM:** Adds all numbers.
-   **MEAN:** The arithmetic average.
-   **MODE:** The most frequently occurring value.
-   **Standard Deviation:** Measures how spread out the values are from
    the mean.

## 9B. Create a table using Forms and generate Reports in Access

1.  Open Access and create a database named `College.accdb`, or reuse
    the database from Question 8B.
2.  Create a `Student` table with these fields:

  Field Name    Data Type
  ------------- ------------
  StudentID     AutoNumber
  StudentName   Short Text
  RollNo        Number
  Department    Short Text
  Year          Number
  PhoneNumber   Short Text

3.  Set `StudentID` as Primary Key.
4.  Save the table as `Student`.
5.  Select the table and choose **Create → Form**.
6.  Save the form as `StudentForm`.
7.  Use the form to enter student records.
8.  Select the table and choose **Create → Report**.
9.  Save the report as `StudentReport`.
10. Open Print Preview to verify the report.

------------------------------------------------------------------------

# Question 10

## 10A. Calculate financial functions such as NPV and IRR using Excel

### Meaning

-   **NPV (Net Present Value):** The present value of future cash flows
    minus the initial investment.
-   **IRR (Internal Rate of Return):** The discount rate at which the
    net present value of the cash flows is zero.

### Step 1 -- Enter cash-flow data

Assume a company invests ₹1,00,000 initially and receives the following
cash flows:

    Year   Cash Flow (₹)
  ------ ---------------
       0         -100000
       1           30000
       2           35000
       3           40000
       4           45000
       5           50000

The initial investment is negative because it is money paid out.

Enter the years in column A and cash flows in column B. This means the
initial investment is in `B2` and future cash flows are in `B3:B7`.

### Step 2 -- Enter discount rate

In `D1`, enter:

``` text
10%
```

You can label `C1` as `Discount Rate`.

### Step 3 -- Calculate NPV

In `D2`, enter:

``` excel
=NPV(D1,B3:B7)+B2
```

Explanation:

-   `D1` is the discount rate.
-   `B3:B7` contains future cash flows for Years 1 to 5.
-   `B2` contains the initial investment at Year 0.

**Important:** Excel's `NPV` function treats the first value in its
range as a cash flow occurring at the end of Period 1. Therefore, when
the initial investment occurs at Year 0, keep it outside the NPV
function and add it separately as shown.

Expected NPV at 10%: approximately **₹48,032.61**.

### Step 4 -- Calculate IRR

In `D3`, enter:

``` excel
=IRR(B2:B7)
```

Format the result as Percentage.

Expected IRR: approximately **25.75%**.

### Step 5 -- Save

Save the workbook as `Financial_Functions_NPV_IRR.xlsx`.

## 10B. Create a table representing a sports team using Access

### Step 1 -- Create a database

1.  Open Microsoft Access.
2.  Select **Blank Database**.
3.  Enter `SportsTeam.accdb`.
4.  Click **Create**.

### Step 2 -- Create the sports table

1.  Select **Create → Table Design**.
2.  Enter these fields:

  Field Name     Data Type
  -------------- ------------
  PlayerID       AutoNumber
  PlayerName     Short Text
  Age            Number
  Gender         Short Text
  Sport          Short Text
  JerseyNumber   Number
  TeamName       Short Text

3.  Select `PlayerID` and click **Primary Key**.
4.  Save the table as `Sports`.

### Step 3 -- Enter player records

1.  Switch to Datasheet View.
2.  Enter at least five player records.
3.  Save the table.

------------------------------------------------------------------------

# Quick Revision

## Excel formulas

  -------------------------------------------------------------------------
  Task                                Formula
  ----------------------------------- -------------------------------------
  DA at 125%                          `=C2*125%`

  HRA at 24%                          `=C2*24%`

  PF at 12%                           `=C2*12%`

  Gross Salary                        `=C2+D2+E2`

  Net Pay                             `=G2-F2`

  Total Marks                         `=SUM(C2:G2)`

  Percentage                          `=H2/500*100`

  Maximum Subject Mark                `=MAX(C2:G2)`

  Minimum Subject Mark                `=MIN(C2:G2)`

  Result (35 marks minimum in every   `=IF(MIN(C2:G2)>=35,"PASS","FAIL")`
  subject)                            

  Sum                                 `=SUM(B2:B6)`

  Mean                                `=AVERAGE(B2:B6)`

  Median                              `=MEDIAN(B2:B6)`

  Mode                                `=MODE.SNGL(B2:B7)`

  Sample Standard Deviation           `=STDEV.S(B2:B7)`

  Population Standard Deviation       `=STDEV.P(B2:B7)`

  NPV                                 `=NPV(D1,B3:B7)+B2`

  IRR                                 `=IRR(B2:B7)`
  -------------------------------------------------------------------------

## Excel chart types

  Chart                    Used for
  ------------------------ -----------------------------------------
  Pie Chart                Household expense distribution
  Clustered Column Chart   Comparing wheat production by companies
  Clustered Bar Chart      Comparing categories horizontally
  Line Chart               Showing yearly sales trends

## Access operations

  Task              Menu / Action
  ----------------- --------------------------------------
  Create database   File → New → Blank Database
  Create table      Create → Table Design
  Set Primary Key   Select field → Primary Key
  Enter records     Datasheet View
  Create form       Select table → Create → Form
  Create report     Select table → Create → Report
  Create query      Create → Query Design
  Run query         Run (`!`)
  Sort ascending    Home → Sort Ascending
  Sort descending   Home → Sort Descending
  Apply filter      Column dropdown → select criteria
  Remove filter     Home → Toggle Filter
  Import Excel      External Data → From File → Excel
  Export to Excel   Select table → External Data → Excel

## Common Access data types

  Data Type    Use
  ------------ -----------------------------------
  AutoNumber   Automatically generated unique ID
  Short Text   Names, addresses, phone numbers
  Number       Age, marks, jersey number
  Date/Time    Dates and times
  Currency     Salary, fees and monetary values
  Yes/No       True/False or Yes/No values

## Suggested practical preparation order

1.  **Excel calculations:** Employee salary and student marks.
2.  **Excel statistics:** SUM, AVERAGE, MEDIAN, MODE and standard
    deviation.
3.  **Excel charts:** Pie, column/bar and line charts.
4.  **Excel financial functions:** NPV and IRR.
5.  **Access basics:** Database, table, fields, data types and primary
    key.
6.  **Access forms and reports:** Create a form, enter records and
    generate a report.
7.  **Access queries:** Select fields, enter criteria and run a query.
8.  **Access sort and filter:** Practise ascending, descending and
    filtering.
9.  **Access import/export:** Import an Excel worksheet and export an
    Access table.

## Final exam tips

-   Save your Excel workbooks with clear file names.
-   Save the Access database as `.accdb`.
-   Always set a suitable Primary Key for a table.
-   Check that formulas are copied to every required row.
-   Use the correct maximum marks when calculating percentages.
-   Read the question carefully before deciding whether MAX/MIN applies
    to each student or the whole class.
-   For result calculations, use the pass mark specified by the
    examiner.
-   Add suitable chart titles, axis titles and legends.
-   Verify the report in Print Preview.
-   Save your work regularly using `Ctrl + S`.
