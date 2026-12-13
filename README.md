# Corporate Data Analysis Tool

A Python-based desktop application designed to simplify data analysis of Excel and CSV files. The tool allows users to upload datasets, explore data, perform grouping and aggregation, generate visualizations, and export analysis results.

## Project Overview

The Corporate Data Analysis Tool helps users analyze structured datasets without writing complex code. It provides an interactive interface to perform common data analysis operations and generate meaningful insights from business data.

## Features

- **File Upload:** Import datasets in Excel (`.xlsx`) and CSV (`.csv`) formats.
- **Dynamic Column Detection:** Automatically identifies available columns in the uploaded dataset.
- **Data Grouping:** Group data using one or multiple columns.
- **Data Aggregation:** Perform operations such as Sum, Average, Minimum, Maximum, and Count.
- **Data Visualization:** Generate charts to understand patterns and trends in the data.
- **Export Results:** Save analysis results as Excel, CSV, and PNG files.
- **Interactive Interface:** Simple desktop interface built using Tkinter.

## Technologies Used

| Technology | Purpose |
|---|---|
| Python | Core programming language |
| Pandas | Data cleaning, manipulation, and aggregation |
| NumPy | Numerical operations |
| Matplotlib | Data visualization |
| Tkinter | Desktop graphical user interface |
| OpenPyXL | Excel file handling (if used in the project) |

## Project Workflow

1. Upload an Excel or CSV dataset.
2. Load and inspect the dataset.
3. Select columns for grouping and analysis.
4. Choose the required aggregation operations.
5. Generate charts to visualize the results.
6. Export the analysis results in the required format.

## Installation and Setup

### 1. Clone the Repository

```bash
git clone <your-repository-url>
```

### 2. Navigate to the Project Directory

```bash
cd Corporate-Data-Analysis-Tool
```

### 3. Install Dependencies

```bash
pip install pandas numpy matplotlib openpyxl
```

### 4. Run the Application

```bash
python home.py
```

Replace `home.py` with your actual Python entry-point filename if it is different.

## Project Structure

```text
Corporate-Data-Analysis-Tool/
│
├── main.py
├── README.md
└── images/
```

*Update this structure to match your actual repository files.*

## Skills Demonstrated

- Data Cleaning and Data Manipulation
- Exploratory Data Analysis
- Data Grouping and Aggregation
- Data Visualization
- Python Programming
- Working with Excel and CSV datasets

## Future Improvements

- Add interactive dashboards.
- Include additional chart types.
- Add missing-value handling and data validation.
- Support larger datasets and advanced filtering.
- Generate automated analytical reports.
## Application Screenshots

### Home Screen
![Home Screen](images/CDA1.png)

### Dataset Preview
![Dataset Preview](images/CDA2.png)

### Analysis Results
![Analysis Results](images/CDA3.png)

### Data Visualization
![Data Visualization](images/CDA4.png)
![Data Visualization](images/CDA5.png)
