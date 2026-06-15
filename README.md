# Sales Analytics Dashboard

A Python project that automatically analyzes sales data from multiple Excel files and generates a professional Excel dashboard with KPIs and charts.

## Features

* Import multiple Excel files automatically
* Merge sales data
* Calculate revenue (CA)
* Count sales and unique customers
* Find the best-performing product
* Find the most sold product
* Generate Excel reports automatically
* Create charts using OpenPyXL

## Technologies

* Python
* Pandas
* OpenPyXL

## Project Structure

```text
sales-analytics-dashboard/
│
├── input/
├── output/
├── main.py
├── requirements.txt
└── README.md
```

## Installation

```bash
pip install -r requirements.txt
```

## Usage

Place your Excel files inside the `input` folder.

Run:

```bash
python main.py
```

The generated report will be available in:

```text
output/report.xlsx
```

## Example KPIs

* Total Revenue
* Number of Sales
* Number of Customers
* Best Product by Revenue
* Most Sold Product

## Author

Akram Dib
