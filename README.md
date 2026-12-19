# Statistical-procedure
Python GUI application for comparing two Excel worksheets with independent column selection. Computes descriptive statistics and sample standard deviation for numerical sociodemographic data. Runs two-sided Mann–Whitney U tests (U, Z, p, effect size r) and exports results to Excel with box plots, explanatory notes and a statistical glossary.

# Excel Statistical Analysis

A Python application with a graphical interface for analysing and comparing data from two Excel worksheets and exporting statistical reports.

## Features

- Select one, multiple, or all columns independently in each group.
- Calculate descriptive statistics:
  - Mean, median and mode
  - Minimum and maximum
  - Interquartile range
  - Sample standard deviation for numerical sociodemographic variables
- Compare corresponding question columns using two-sided Mann–Whitney U tests.
- Report U statistics, Z scores, p-values and effect sizes (r).
- Export results to Excel with box plots, explanatory notes and a statistical glossary.

## Workflow

1. Open the application.
2. Select the Excel worksheets to analyse.
3. Choose the columns for each group.
4. Run the analysis.
5. Export the results to Excel.

## Statistical Interpretation

Descriptive statistics summarise the selected data. The two-sided Mann–Whitney U test assesses differences between two independent groups.

Corresponding columns should represent the same question or variable in both groups. Matching columns does not imply paired observations: this test is intended for independent samples.

Interpret p-values alongside effect sizes, sample characteristics and the research context. A significant result does not necessarily indicate a difference in medians unless additional assumptions about the distributions are met.

## Output

The exported Excel report includes:

- Descriptive statistics
- Mann–Whitney U test results
- Effect sizes
- Box plots
- Explanatory notes
- A statistical glossary

## License and Intellectual Property

Copyright © 2026 Pedro Alexandre Clemente Fernandes, PhD.

All rights reserved.

This software is distributed under a Restricted Scientific Research Software License.

Its use is limited to authorised scientific and academic research activities. Redistribution, modification, commercial exploitation, and use in other research projects require prior written authorisation, except where permitted by applicable law.

Scientific publications resulting from the use of this software must appropriately acknowledge and cite the software and its author.

See the LICENSE file for the complete terms.

## Author

Pedro Fernandes, PhD
