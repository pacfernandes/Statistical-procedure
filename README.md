# Statistical Procedure

## Statistical Analysis and Psychometric Reliability Software

A Python-based scientific software suite with graphical user interfaces for statistical data analysis, independent-group comparisons, questionnaire reliability assessment, and automated scientific reporting.

The software is designed to support researchers, academics, and postgraduate students in the statistical analysis of quantitative research data.

## 1. Statistical Analysis Module

### Features

- Import data from Excel worksheets.
- Select one, multiple, or all variables independently in each group.
- Compute descriptive statistics:
  - Mean, median, and mode.
  - Minimum and maximum.
  - Interquartile range (IQR).
  - Sample standard deviation for numerical sociodemographic variables.
- Perform two-sided Mann–Whitney U tests for independent samples.
- Calculate and report:
  - Mann–Whitney U statistic.
  - Standardised Z statistic.
  - p-value.
  - Effect size (r).
- Generate box plots.
- Export statistical results, explanatory notes, and statistical glossaries to Excel.

## 2. Psychometric Reliability Module

### Features

- Classical Cronbach's alpha.
- Standardised Cronbach's alpha.
- McDonald's omega.
- 95% confidence intervals for Cronbach's alpha using bootstrap resampling.
- Corrected item-total correlations.
- Cronbach's alpha if an item is deleted.
- Inter-item correlation analysis.
- Identification of items requiring further examination.
- Detection of items with undefined correlations.
- Independent-group and pooled-sample reliability analysis.
- Automated statistical interpretation and conclusions.
- Export of psychometric results to Excel.

### Advanced Psychometric Analysis — ADORA

The dedicated ADORA analysis mode additionally supports:

- Reliability assessment across questionnaire dimensions and competency domains.
- Ordinal alpha based on polychoric correlations.
- Diagnostics of non-positive-semidefinite correlation matrices.
- Exploratory factor analysis (EFA).
- Parallel analysis.
- Kaiser–Meyer–Olkin (KMO) measure.
- Bartlett's test of sphericity.
- Factor loadings and dimensionality diagnostics.
- Automated scientific tables, graphical outputs, and manuscript-supporting text.

## 3. Installation

The software requires Python 3 and the following libraries:

- NumPy
- Pandas
- SciPy
- OpenPyXL
- Matplotlib
- Pillow
- XlsxWriter
- Python-docx
- Tkinter

Install the required Python packages:

```bash
python -m pip install numpy pandas scipy openpyxl matplotlib pillow xlsxwriter python-docx
```

The applications can be executed in Python environments such as Anaconda and Spyder or directly from the command line.

## 4. Workflow

1. Launch the appropriate application.
2. Import the Excel file.
3. Select the variables or questionnaire items.
4. Perform the statistical or psychometric analysis.
5. Review the results and automated interpretations.
6. Export the results to Excel.

## 5. Statistical and Scientific Considerations

The software supports statistical interpretation but does not replace scientific judgement.

- Mann–Whitney U tests are intended for independent samples.
- Statistical significance should be interpreted alongside effect sizes, uncertainty, sample characteristics, and research objectives.
- Unadjusted p-values should be interpreted carefully when multiple comparisons are performed.
- Cronbach's alpha does not establish construct validity or unidimensionality.
- McDonald's omega depends on the adequacy of the underlying measurement model.
- Items with constant responses may produce undefined correlations.
- Ordinal reliability estimates require appropriate and stable correlation matrices.
- Exploratory factor analysis does not establish confirmatory evidence of measurement validity.
- Questionnaire items must be appropriately coded before analysis.
- Automated item diagnostics should not be used as automatic criteria for item deletion.

## Example Dataset

A synthetic questionnaire dataset is provided in
the `examples/` directory to demonstrate the
software's statistical and psychometric capabilities.

The dataset contains artificially generated responses
from two independent groups and does not include
real participant data.

Original research datasets are not publicly
distributed in order to protect participant
confidentiality and comply with ethical and
data protection requirements.

## 6. Scientific Reproducibility

The software aims to promote transparent and reproducible statistical workflows through explicit computational procedures, documented statistical methods, numerical results, graphical outputs, and explanatory reports.

Researchers should identify the software version used in their analyses and report the relevant statistical assumptions and limitations.

## 7. Citation

If you use this software in academic or scientific research, please cite the author and the corresponding software version.

Fernandes, P. A. C. (2026). *Statistical Procedure: Statistical Analysis and Psychometric Reliability Software* [Computer software]. GitHub.

For additional citation information, consult the `CITATION.cff` file in this repository.

## 8. Author

**Pedro Alexandre Clemente Fernandes, PhD**

Research interests:

- Mathematics and Statistics
- Computational Statistics
- Statistical Modelling
- Artificial Intelligence
- Cybersecurity
- Digital Forensics
- Anomaly Detection
- Benford's Law

ORCID: https://orcid.org/0000-0002-6026-4687

## 9. License and Intellectual Property

Copyright © 2026 Pedro Alexandre Clemente Fernandes, PhD.

All rights reserved.

This software is distributed under a Restricted Scientific Research Software License.

Its use is limited to authorised scientific and academic research activities. Redistribution, modification, commercial exploitation, and use in other research projects require prior written authorisation, except where permitted by applicable law.

Scientific publications resulting from the use of this software must appropriately acknowledge and cite the software and its author.

See the `LICENSE` file for the applicable terms.
