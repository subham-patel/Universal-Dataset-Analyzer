

# 🚀 Universal Dataset Analyzer

**An Automated Exploratory Data Analysis (EDA) Tool Built with Python**

Universal Dataset Analyzer is a Python-based desktop application that makes data analysis simple, fast, and easy to understand.

It helps users explore datasets, identify data-quality issues, understand important patterns, visualize numerical data, and automatically generate detailed HTML reports — without writing complicated analysis code.

Whether you are a student, beginner, or data enthusiast, this tool helps you understand your data in just a few clicks.

---

## 📌 About the Project

Working with datasets often involves checking missing values, finding duplicate records, understanding data distributions, and identifying relationships between columns.

Doing all these tasks manually can take time.

**Universal Dataset Analyzer automates these common tasks in one application.**

Simply select your dataset, start the analysis, and let the application generate useful insights and visualizations.

The application provides two ways to analyze data:

- **Graphical User Interface (GUI):** A simple desktop interface for selecting and analyzing files.
- **Command-Line Interface (CLI):** Run data analysis directly from the terminal using simple commands.

## ✨ Key Features

### 📂 1. Multiple File Format Support
Load and analyze different types of datasets:
- CSV (`.csv`)
- Excel (`.xlsx`, `.xls`)
- JSON (`.json`)

### 📊 2. Dataset Overview
Get a quick understanding of your dataset, including:
- Total number of rows and columns.
- Numerical and categorical columns.
- Column data types.
- Dataset memory usage.

### 🔍 3. Missing Value Analysis
Automatically identifies missing or empty values in your dataset and displays their counts and percentages.

### 🔁 4. Duplicate Record Detection
Finds repeated rows so you can identify possible duplicate records in your data.

### 📈 5. Statistical Analysis
Generates statistical summaries to help understand your data.

- Numerical statistics such as mean, standard deviation, minimum, and maximum.
- Categorical statistics such as unique values and most frequent categories.

### ⚠️ 6. Outlier Detection
Identifies potential outliers in numerical columns using the **Interquartile Range (IQR) method**.

### 🔗 7. Correlation Analysis
Checks relationships between numerical columns and identifies strong positive or negative correlations.

### 📉 8. Data Visualization
Automatically generates visual charts, including:
- Histograms to understand numerical data distributions.
- Correlation heatmaps to visualize relationships between numerical columns.

### 📝 9. Automated HTML Report
Creates a detailed, self-contained HTML report containing:
- Dataset preview.
- Dataset overview.
- Missing-value analysis.
- Duplicate-row analysis.
- Statistical summaries.
- Outlier analysis.
- Correlation analysis.
- Data visualizations.
- Automated recommendations.

The generated report can be opened in any modern web browser.

### 💡 10. Automated Recommendations
Provides simple suggestions based on the analysis results to help users investigate missing values, duplicates, outliers, and correlations.

---

## 🛠️ Technologies Used

| Technology | Purpose |
|---|---|
| Python | Main programming language |
| Pandas | Data loading and analysis |
| NumPy | Numerical calculations |
| Matplotlib | Data visualization |
| Tkinter | Desktop graphical interface |
| HTML & CSS | Analysis report design |

## ⚙️ How the Application Works

The application follows a simple workflow:

1. **Select a Dataset:** Choose a CSV, Excel, or JSON file.
2. **Load the Data:** The application reads the dataset using Pandas.
3. **Analyze the Data:** It checks missing values, duplicates, statistics, outliers, and correlations.
4. **Generate Visualizations:** It creates histograms and a correlation heatmap where applicable.
5. **Create the Report:** It automatically generates a detailed HTML report.
6. **View the Results:** Open the report in your browser and explore the findings.

## 💻 Installation and Setup

Follow these steps to run the project on your computer.

### Step 1: Clone the Repository

```bash
git clone https://github.com/YOUR-USERNAME/Universal-Dataset-Analyzer.git
```

### Step 2: Navigate to the Project Folder

```bash
cd Universal-Dataset-Analyzer
```

### Step 3: Install Dependencies

```bash
python -m pip install -r requirements.txt
```

### Step 4: Run the Application

```bash
python dataset_analyzer.py
```

The desktop application will open. Select your dataset and click **Analyze Dataset** to begin.

## 📌 Command-Line Usage

You can also use the application directly from your terminal.

**Analyze a CSV file:**

```bash
python dataset_analyzer.py data.csv
```

**Choose a custom report location:**

```bash
python dataset_analyzer.py data.csv --output reports/report.html
```

**Analyze a specific Excel worksheet:**

```bash
python dataset_analyzer.py data.xlsx --sheet Sheet1
```

**Automatically open the generated report:**

```bash
python dataset_analyzer.py data.csv --open-report
```

## 📦 Dependencies

### Main Dependencies

```bash
pip install pandas numpy matplotlib
```

### Optional Dependencies

```bash
pip install openpyxl xlrd tkinterdnd2
```

| Package | Purpose |
|---|---|
| `pandas` | Dataset loading and analysis |
| `numpy` | Numerical operations |
| `matplotlib` | Charts and visualizations |
| `openpyxl` | Reading `.xlsx` files |
| `xlrd` | Reading `.xls` files |
| `tkinterdnd2` | Drag-and-drop functionality |

**Note:** Tkinter is included with many Python installations. Some Linux systems may require a separate operating-system package.

## 📁 Project Structure

```text
Universal-Dataset-Analyzer/
│
├── dataset_analyzer.py       # Main Python application
├── README.md                 # Project documentation
└── requirements.txt          # Project dependencies
```

## 📄 Generated Output

After successful analysis, the application generates an HTML report.

The report provides a complete overview of the dataset, important statistical information, potential data-quality issues, charts, and recommendations.

**Output file:** `dataset_analysis_report.html` by default.

You can open this report in your browser without needing to install any additional report-viewing software.

## 🖥️ Platform Compatibility

This is a Python desktop application that can run on:

- Windows
- macOS
- Linux

A compatible Python installation and Tkinter support are required.

## 🎯 Project Objectives

The main objectives of this project are:

- To simplify Exploratory Data Analysis.
- To automate common data-analysis tasks.
- To identify basic data-quality issues.
- To make data insights easier to understand through visualizations.
- To generate professional and reusable HTML analysis reports.
- To provide a beginner-friendly data-analysis experience.

## 🔮 Future Improvements

Some features that could be added in future versions include:

- Interactive dashboards.
- Automatic data-cleaning options.
- More visualization types.
- Export reports to PDF.
- Advanced statistical analysis.
- Machine-learning-based data insights.

*These are possible future enhancements and are not included in the current version.*

## 👨‍💻 Author

**Developed with Python and a passion for Data Analysis.**

## ⭐ Support

If you find this project useful, consider giving the repository a **Star ⭐** on GitHub.

Your support and feedback are always appreciated!

---

**Universal Dataset Analyzer | Making Data Analysis Simple, Fast, and Accessible.**

