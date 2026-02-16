# Monthly Payment Calculator 🏠

A modern, dark-themed GUI application for estimating monthly housing costs in California.

## Features

- **Monthly Payment Breakdown:** Principal & Interest, Property Tax, Mello-Roos, Insurance, HOA, PMI.
- **Mello-Roos Detection:** Automatically flags potential Mello-Roos / Special Assessments by comparing actual tax bills vs. Prop 13 baselines.
- **Zip Code Tax Lookup:** Auto-fills base tax rates for ~160 Bay Area zip codes and major CA cities.
- **HO-6 Insurance Estimate:** Auto-estimates condo insurance if left blank (customizable).
- **Save to Excel:** Appends calculation results to `property_comparison.xlsx` for easy comparison of multiple properties.
- **Cost per Sqft:** Calculates and displays monthly cost per square foot.

## Installation

### Option A: Standalone App (macOS)
Download the latest release and run `Monthly Payment Calculator.app`. No Python installation required.

### Option B: Run from Source

1.  **Clone the repository:**
    ```bash
    git clone https://github.com/YOUR_USERNAME/monthly-payment-calculator.git
    cd monthly-payment-calculator
    ```

2.  **Install dependencies:**
    ```bash
    pip3 install -r requirements.txt
    ```

3.  **Run the app:**
    ```bash
    python3 estimate.py
    ```

## Usage

1.  **Enter Loan Details:** Home price, down payment (%), interest rate, loan term.
2.  **Enter Property Costs:** HOA fees, PMI rate (if <20% down).
3.  **Property Analysis:**
    - Enter **Zip Code** and click "Look up" to set the base tax rate.
    - Enter **Assessed Value** and **Current Tax Bill** from the listing to detect Mello-Roos.
4.  **Save Results:** Click "Save to Spreadsheet" to log the current scenario to Excel.
5.  **Share:** To share the app with others (e.g., family), zip the `.app` bundle from the `dist/` folder.

## Building the Standalone App

To build the macOS `.app` bundle locally:

```bash
pip3 install pyinstaller openpyxl
bash build_app.sh
```

The output will be in `dist/Monthly Payment Calculator.app`.

## License

MIT License. Free to use and modify.
