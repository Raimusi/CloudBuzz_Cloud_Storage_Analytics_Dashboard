# CloudBuzz \| Electric Cloud Intelligence

**A desktop-based cloud storage data analytics dashboard built with
Python, Tkinter, Pandas, NumPy and R.**

CloudBuzz is a data analysis application developed for **BuzzCloud Data
Ltd (BCD)**. It transforms Eurostat-style Excel and CSV datasets into a
cleaned analytical workspace where users can explore cloud-storage
adoption, compare countries and demographic groups, review key findings,
validate a linear-regression forecast, and export analytical reports.

The application uses a desktop interface built with **Tkinter**. It
includes a dashboard overview, dataset workspace, six research-question
analyses, visual analytics, result tables, data-quality reporting and
optional statistical analysis through **R**.

> **Project status:** Functional academic analytics project. Forecasts
> and findings depend on the dataset uploaded by the user. The model's
> outputs are estimates and should not be treated as guaranteed future
> values.

------------------------------------------------------------------------

## Dashboard preview

![CloudBuzz dashboard preview](assets/cloudbuzz-dashboard.png)

**To display the screenshot on GitHub:** create an `assets` folder in
the repository and upload the dashboard screenshot using the exact
filename `cloudbuzz-dashboard.png`. If you prefer to keep the screenshot
in the repository root, change the image path above to
`![CloudBuzz dashboard](cloudbuzz-dashboard.png)`.

------------------------------------------------------------------------

## Contents

-   [Project overview](#project-overview)
-   [Main features](#main-features)
-   [Dashboard information](#dashboard-information)
-   [Research questions and analysis](#research-questions-and-analysis)
-   [Data processing workflow](#data-processing-workflow)
-   [Technology stack](#technology-stack)
-   [Project structure](#project-structure)
-   [System requirements](#system-requirements)
-   [Installation](#installation)
-   [Running the application](#running-the-application)
-   [Using the dashboard](#using-the-dashboard)
-   [Python and R integration](#python-and-r-integration)
-   [Forecasting and model
    evaluation](#forecasting-and-model-evaluation)
-   [Data quality and limitations](#data-quality-and-limitations)
-   [Example dataset results](#example-dataset-results)
-   [Troubleshooting](#troubleshooting)
-   [Future improvements](#future-improvements)
-   [Author and project purpose](#author-and-project-purpose)
-   [License](#license)

------------------------------------------------------------------------

## Project overview

CloudBuzz provides a single desktop workspace for analysing
cloud-storage adoption data. The application reads spreadsheet data,
identifies relevant metadata and year columns, converts the source
worksheets into a consistent analytical structure, and makes the
resulting information available for research and visualisation.

The dashboard is designed to help users answer questions such as:

-   Which country experienced the greatest increase in cloud-storage use
    over the selected historical period?
-   Which age group showed the largest average increase between 2019 and
    2020?
-   What values does a country-level linear trend model estimate for
    2023?
-   Which country recorded the highest overall cloud-storage usage in
    2020?
-   Which country experienced the largest decrease between 2019 and
    2020?
-   Which age group recorded the highest average usage in 2020?

The application also provides a worksheet explorer, data-quality
information, result tables, visual charts, regression validation
metrics, report exports and an optional R-based statistical summary.

## Main features

### 1. Dataset upload and processing

-   Upload Excel workbooks (`.xlsx`, `.xlsm`, `.xls`) and CSV files.
-   Read and process multiple selected source files.
-   Parse Eurostat-style worksheet metadata, including individual type,
    unit of measure and information-society indicator.
-   Detect country/geographical entity fields and year columns.
-   Convert source worksheet data into a consistent analytical dataset.
-   Retain relevant source context such as country, year, indicator,
    population type and worksheet.
-   Track the number of valid observations, countries/locations,
    worksheets and skipped values.

### 2. Interactive desktop dashboard

-   Dashboard overview with key dataset indicators.
-   Navigation for Overview, Data workspace, Research questions, Key
    findings, Visual analytics, Result tables and Data quality.
-   Upload and remove dataset controls.
-   Open table tabs for inspecting worksheet and analysis results.
-   Export report functionality.
-   Dataset status indicator and local-workspace label.

### 3. Research-question analysis

The dashboard provides six built-in analytical questions. Results are
calculated from the data currently loaded into the application.

### 4. Visual analytics

The application draws charts using the **Tkinter Canvas** interface.
This avoids requiring Matplotlib for the dashboard's built-in chart
rendering.

### 5. Regression validation

The application evaluates its linear-regression approach using
chronological holdout observations and displays model performance
measures, including:

-   R-squared (R²)
-   Root Mean Squared Error (RMSE)
-   Mean Absolute Error (MAE)
-   Mean Squared Error (MSE)
-   Residual Standard Error (RSE)
-   Number of test observations

### 6. Data-quality reporting

The data-quality section reports information such as:

-   Source file name
-   Worksheets found
-   Data worksheets successfully loaded
-   Valid numeric observations
-   Countries/locations identified
-   Historical year range
-   Duplicate records removed
-   Blank, flagged or non-numeric values skipped

Missing values are not automatically replaced with zero.

### 7. Python and R statistical integration

CloudBuzz can optionally call R through `Rscript`. The application sends
the cleaned dataset from Python to a temporary CSV file, executes an R
script, receives the resulting statistical summary through another CSV
file, and displays the returned table in the dashboard.

### 8. Export options

The dashboard includes controls for exporting analytical reports and
cleaned data. The exact available output depends on the export action
and the data currently loaded.

------------------------------------------------------------------------

## Dashboard information

The supplied dashboard screenshot shows the following example dataset
overview:

  Dashboard indicator        Example value
  ------------------------ ---------------
  Valid observations                11,730
  Countries/locations                   43
  Historical year range         2014--2020
  Data worksheets parsed                48

The screenshot also shows an example regression-validation panel:

  Model metric          Example value
  ------------------- ---------------
  R-squared (R²)                0.882
  RMSE                          4.514
  MAE                           3.590
  MSE                          20.375
  RSE                           4.582
  Test observations                68

These are example values from the dataset and analysis run shown in the
screenshot. They are not fixed application constants. Uploading a
different dataset or changing the analysis can produce different
results.

------------------------------------------------------------------------

## Research questions and analysis

  -----------------------------------------------------------------------
  ID                      Research question       Analytical approach
  ----------------------- ----------------------- -----------------------
  Q1                      Which country           Compares country-level
                          experienced the largest values for 2014 and
                          increase in             2020 and calculates the
                          cloud-storage usage     change in percentage
                          between 2014 and 2020?  points.

  Q2                      Which age group had the Compares age-group
                          largest average         observations across
                          increase in             countries and
                          cloud-storage use       calculates the mean
                          between 2019 and 2020?  change.

  Q3                      What does the linear    Applies country-level
                          trend model forecast    linear trend fitting,
                          for cloud-storage usage validates predictions
                          in 2023?                using chronological
                                                  holdout observations
                                                  and produces 2023
                                                  estimates.

  Q4                      Which country had the   Ranks available
                          highest overall         country-level 2020
                          cloud-storage usage in  observations.
                          2020?                   

  Q5                      Which country           Calculates the
                          experienced the largest 2019--2020 change and
                          decrease in             identifies the largest
                          cloud-storage usage     negative movement.
                          between 2019 and 2020?  

  Q6                      Which age group had the Calculates and ranks
                          highest average         mean 2020 usage by age
                          cloud-storage usage in  group across countries.
                          2020?                   
  -----------------------------------------------------------------------

**Important interpretation note:** Q3 currently uses the application's
all-individual cloud-storage series. If a particular assessment brief or
research specification requires a different population segment, the
filter must be changed and the model rerun before presenting the result
as that segment's forecast.

------------------------------------------------------------------------

## Data processing workflow

The application follows this general processing sequence:

1.  **File selection:** The user selects one or more supported Excel or
    CSV files.
2.  **Worksheet reading:** Excel worksheets are read and examined for
    relevant data and metadata.
3.  **Metadata extraction:** The parser looks for fields such as
    individual type, unit of measure and information-society indicator.
4.  **Geographical field detection:** The parser identifies the country
    or geographical entity column.
5.  **Year detection:** Year columns are identified from the worksheet
    structure.
6.  **Data transformation:** Wide worksheet layouts are converted into a
    consistent record-based dataset.
7.  **Data cleaning:** Blank, non-numeric and flagged values are handled
    according to the parser's cleaning rules.
8.  **Quality checks:** The application calculates dataset-level quality
    indicators and tracks skipped values and duplicates.
9.  **Analysis:** The cleaned dataset is used by the six
    research-question functions.
10. **Presentation:** Findings are shown through dashboard metrics,
    charts and result tables.
11. **Export:** The user can export available cleaned data and
    analytical reports.

### Missing-value policy

CloudBuzz does not automatically convert missing observations into zero.
This is important because a missing statistical observation does not
necessarily mean that the measured value was zero. Treating missing data
as zero could distort averages, comparisons, trends and forecasts.

------------------------------------------------------------------------

## Technology stack

  -----------------------------------------------------------------------
  Technology                          Role in the project
  ----------------------------------- -----------------------------------
  Python                              Main programming language and
                                      application logic

  Tkinter                             Desktop graphical user interface

  Tkinter Canvas                      Built-in chart drawing and visual
                                      elements

  Pandas                              Spreadsheet reading, data
                                      transformation, cleaning and
                                      analysis

  NumPy                               Numerical operations and
                                      calculations

  OpenPyXL                            Excel workbook support through
                                      Pandas

  R                                   Optional supplementary statistical
                                      analysis

  Rscript                             Runs the R analysis from the Python
                                      application

  CSV                                 Temporary data exchange between
                                      Python and R
  -----------------------------------------------------------------------

**Optional dependency:** Pillow (`PIL`) is used for the soft
gradient/background artwork. The application includes a fallback when
Pillow is not installed.

------------------------------------------------------------------------

## Project structure

A simple recommended GitHub repository structure is:

``` text
CloudBuzz/
│
├── CloudBuzz_BCD_Analytics_Dashboard.py
├── README.md
├── requirements.txt
├── .gitignore
│
└── assets/
    └── cloudbuzz-dashboard.png
```

The source application is currently organised as a single Python file.
The dataset is selected by the user at runtime and does not need to be
committed to the repository.

### Suggested `requirements.txt`

Create a file named `requirements.txt` containing:

``` text
pandas
numpy
openpyxl
Pillow
```

Pillow is optional for the background artwork. Tkinter is normally
included with standard Python installations on Windows. R is installed
separately and is not a Python package.

------------------------------------------------------------------------

## System requirements

-   Windows, macOS or Linux with a graphical desktop environment.
-   Python 3.10 or later recommended.
-   Tkinter support in the Python installation.
-   Pandas.
-   NumPy.
-   OpenPyXL for Excel workbook support.
-   Pillow is optional.
-   R installation with `Rscript` available if the optional R analysis
    feature is required.
-   A compatible Eurostat-style Excel workbook or CSV dataset.

**Note:** The application uses a desktop GUI. It is not a browser-based
web application and should be launched in an environment that supports
Tkinter windows.

------------------------------------------------------------------------

## Installation

### 1. Clone the repository

``` bash
git clone https://github.com/YOUR-USERNAME/CloudBuzz.git
```

Replace `YOUR-USERNAME` with your GitHub username.

### 2. Open the project folder

``` bash
cd CloudBuzz
```

### 3. Create a virtual environment (recommended)

``` bash
python -m venv .venv
```

On Windows:

``` bash
.venv\Scripts\activate
```

On macOS or Linux:

``` bash
source .venv/bin/activate
```

### 4. Install Python dependencies

``` bash
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

If you do not want to use a requirements file, install the main packages
directly:

``` bash
python -m pip install pandas numpy openpyxl Pillow
```

### 5. Check Tkinter

Run:

``` bash
python -m tkinter
```

A small Tkinter test window should appear. If it does not, install or
enable Tkinter for your Python distribution.

------------------------------------------------------------------------

## Running the application

From the project directory, run:

``` bash
python CloudBuzz_BCD_Analytics_Dashboard.py
```

The CloudBuzz desktop dashboard should open. Use **UPLOAD DATASET** to
select your source Excel workbook or CSV file.

If you use Python IDLE, open the `.py` file in IDLE and select **Run →
Run Module**.

------------------------------------------------------------------------

## Using the dashboard

### Step 1 --- Upload a dataset

1.  Launch CloudBuzz.
2.  Select **UPLOAD DATASET**.
3.  Browse to your Excel workbook or CSV file.
4.  Select the required file(s).
5.  Wait for the data-loading process to finish.
6.  Review the dashboard overview and data-quality information.

### Step 2 --- Review the dataset

Use **Data workspace** to inspect the loaded dataset and worksheet
information. The worksheet explorer allows the user to select and
inspect source worksheets.

### Step 3 --- Run the research analyses

Open **Research questions** and select the required analysis. The
dashboard calculates the result using the loaded data and presents the
output in the relevant result area.

### Step 4 --- Explore the findings

Use the following sections:

-   **Key findings** to review important analytical outputs.
-   **Visual analytics** to explore charts.
-   **Result tables** to inspect detailed numerical results.
-   **Data quality** to review the processing summary and
    missing/flagged-value information.

### Step 5 --- Review model performance

Run Q3 to generate the forecast and populate the regression-validation
information. Review R², RMSE, MAE, MSE, RSE and the test-observation
count before interpreting the forecast.

### Step 6 --- Run optional R analysis

If R is installed and `Rscript` can be found, use the R analysis option
to generate a supplementary annual statistical summary.

### Step 7 --- Export results

Use **EXPORT REPORT** or the available export controls to save the
report or cleaned data for further review.

### Step 8 --- Remove the dataset

Use **REMOVE DATASET** when you want to clear the currently loaded
dataset from the application workspace.

------------------------------------------------------------------------

## Python and R integration

CloudBuzz's main application and research-question calculations are
implemented in Python. An optional R feature provides a supplementary
statistical summary.

The integration uses a file-based process:

1.  Python checks whether `Rscript` is available.
2.  The cleaned dataset is exported to a temporary CSV file.
3.  Python writes an R script into the temporary working directory.
4.  Python executes the R script using a subprocess.
5.  R reads the CSV data and calculates annual statistics.
6.  R writes the output to a second CSV file.
7.  Python reads the returned file and displays the statistical summary
    in a result table.
8.  Temporary files are removed when the temporary-directory context
    ends.

The R summary includes:

-   Year
-   Number of observations
-   Mean
-   Median
-   Standard deviation
-   Minimum
-   Maximum

This is a **Python-to-R subprocess integration using CSV files**. It is
not a direct shared-memory connection between Python and R.

### Installing R

Download and install R from the official R Project website:

https://www.r-project.org/

After installation, make sure `Rscript` is available on the system PATH.
Restart the terminal or application after changing PATH settings.

------------------------------------------------------------------------

## Forecasting and model evaluation

The forecasting component uses a linear trend approach. Historical year
and value observations are used to fit a line, which is then used to
estimate a future value.

The application also uses chronological holdout validation. Earlier
observations are used for training, while later observations are held
out for testing. This provides a more realistic evaluation than randomly
mixing historical observations when the purpose is to forecast future
years.

### Evaluation metrics

  -----------------------------------------------------------------------
  Metric                  Meaning                 Interpretation
  ----------------------- ----------------------- -----------------------
  R²                      Coefficient of          Indicates how much
                          determination           variation in the
                                                  held-out values is
                                                  explained by the model.

  RMSE                    Root Mean Squared Error Typical error
                                                  magnitude, with larger
                                                  errors receiving
                                                  greater weight.

  MAE                     Mean Absolute Error     Average absolute
                                                  difference between
                                                  actual and predicted
                                                  values.

  MSE                     Mean Squared Error      Average squared
                                                  prediction error.

  RSE                     Residual Standard Error An estimate of residual
                                                  error in the model.

  Test observations       Number of held-out      Shows how many
                          observations            predictions contributed
                                                  to the reported
                                                  validation results.
  -----------------------------------------------------------------------

Where values are percentages, RMSE and MAE are expressed in **percentage
points (pp)**. For example, an error of 4.5 percentage points is not the
same as a 4.5% relative error.

### Example validation output

The dashboard screenshot shows:

-   R²: 0.882
-   RMSE: 4.514 percentage points
-   MAE: 3.590 percentage points
-   MSE: 20.375
-   RSE: 4.582
-   Held-out observations: 68

These values describe one example run. They should be recalculated
whenever the dataset, filters or model procedure changes.

### Forecast limitations

A linear trend is a relatively simple model. It assumes that historical
movement provides a useful approximation of future movement. Real
adoption patterns may change because of economic conditions, technology
changes, infrastructure, regulation, consumer behaviour or other
factors. Forecasts should therefore be interpreted alongside their
validation errors and relevant business information.

------------------------------------------------------------------------

## Data quality and limitations

### Data quality considerations

-   Source workbooks may contain metadata rows before the actual
    observations.
-   Worksheets may use different layouts or labels.
-   Some observations may be blank, flagged or non-numeric.
-   Countries and aggregate geographical groups need to be distinguished
    when country-level comparisons are performed.
-   Historical coverage may vary between countries and demographic
    groups.
-   Forecast quality depends on the number and consistency of available
    historical observations.

### Current project limitations

-   The parser is designed around the structure of the supported
    Eurostat-style source files; unrelated spreadsheet formats may not
    be interpreted correctly.
-   Results depend on the quality, coverage and definitions of the
    uploaded dataset.
-   A linear trend model may not capture sudden changes, non-linear
    adoption patterns or external influences.
-   Some analyses require specific years to be present. For example, Q1
    requires 2014 and 2020 observations, while Q2 and Q5 require 2019
    and 2020 observations.
-   The optional R feature requires a working R installation and an
    accessible `Rscript` executable.
-   The interface is a local desktop application rather than a hosted
    multi-user service.
-   The screenshot's dashboard metrics are example outputs, not
    guaranteed results for every dataset.

------------------------------------------------------------------------

## Example dataset results

The following results were obtained from one example run using the
project workbook described during development. They are included to
illustrate the type of output the application can produce.

  -----------------------------------------------------------------------
  Analysis                            Example finding
  ----------------------------------- -----------------------------------
  Q1 --- Largest 2014--2020 increase  Hungary: 12.12% in 2014 to 56.69%
                                      in 2020, an increase of 44.57
                                      percentage points.

  Q2 --- Largest average age-group    Age group 35--44: average increase
  increase, 2019--2020                of approximately 4.086 percentage
                                      points across 36 countries.

  Q4 --- Highest overall 2020 usage   Iceland: 68.46%, followed by
                                      Sweden: 64.35%.

  Q5 --- Largest 2019--2020 decrease  Serbia: 18.53% to 13.78%, a
                                      decrease of 4.75 percentage points.

  Q6 --- Highest average age-group    Age group 16--24: approximately
  usage in 2020                       57.917% across 35 countries.
  -----------------------------------------------------------------------

These are dataset-specific example findings. Re-run the analyses on the
source workbook to reproduce them. Different source data or data
revisions may result in different values.

------------------------------------------------------------------------

## Troubleshooting

### The application does not open

-   Confirm that Python is installed.
-   Run the application from a terminal to view any error messages.
-   Check that Tkinter is available by running `python -m tkinter`.
-   Confirm that the required packages are installed in the same Python
    environment used to launch the application.

### `ModuleNotFoundError: No module named 'pandas'`

Install Pandas in the active Python environment:

``` bash
python -m pip install pandas
```

If you use IDLE, make sure the package is installed for the same Python
version that runs IDLE.

### Excel workbook cannot be read

Install or update OpenPyXL:

``` bash
python -m pip install --upgrade openpyxl
```

Also check that the workbook is not corrupted and is in one of the
supported formats.

### R analysis reports that Rscript cannot be found

-   Install R.
-   Add the R `bin` directory to your system PATH.
-   Confirm that `Rscript` can be found from a new terminal.
-   Restart CloudBuzz after updating PATH.

### A research question returns an error or no result

-   Confirm that a dataset is loaded.
-   Check that the workbook contains the required indicator and
    population group.
-   Check that the years needed by the analysis are available.
-   Review the Data quality section for skipped or missing observations.
-   Use a compatible source workbook with the expected Eurostat-style
    layout.

------------------------------------------------------------------------

## Future improvements

Potential future development work includes:

-   Add automated tests for more workbook layouts and edge cases.
-   Expand support for additional data sources and file structures.
-   Add user-selectable years, indicators and demographic filters.
-   Add alternative forecasting methods and compare them against the
    linear trend model.
-   Provide prediction intervals and clearer uncertainty visualisations.
-   Add automated report templates with charts and explanatory findings.
-   Improve accessibility, keyboard navigation and interface scaling.
-   Package the desktop application for easier installation.
-   Add a reproducible sample dataset and example analysis workflow,
    subject to data licensing and redistribution permissions.

------------------------------------------------------------------------

## Author and project purpose

CloudBuzz was developed as an applied data-analysis project for
**BuzzCloud Data Ltd (BCD)**. It demonstrates the use of Python for data
ingestion, cleaning, transformation, statistical analysis,
visualisation, forecasting and report generation, with optional
integration of R for supplementary statistical calculations.

The project is intended for educational and demonstration purposes. It
illustrates how raw spreadsheet data can be transformed into structured
findings that support research and business decision-making.

------------------------------------------------------------------------

## License

No licence has been specified for this repository yet. If you intend to
make the source code reusable by the public, add a licence file such as
an MIT Licence after confirming that you have the rights to publish the
code and any included assets or datasets.

**Dataset note:** Do not upload third-party datasets unless their
licence or terms of use permit redistribution. You can instead explain
how users can obtain the source data themselves.
