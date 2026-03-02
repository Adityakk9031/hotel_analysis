# Hotel Bookings Analysis

## Overview
This project contains a comprehensive analysis of hotel bookings data, including data cleaning, aggregation, visualization, and business reporting.

## Contents
- `hotel_analysis.py`: Main Python script to run the analysis.
- `hotel_analysis.ipynb`: Jupyter notebook version.
- `cleaned_hotel_bookings.csv`: The cleaned dataset.
- `summary_report.pdf`: Executive summary of findings.
- `analysis_presentation.pptx`: Presentation slides.
- `*.csv`: Various aggregated summary files.
- `*.png`: Visualization image files.

## How to Run
1. Ensure Python 3.8+ is installed.
2. Install dependencies:
   ```bash
   pip install pandas matplotlib fpdf python-pptx numpy
   ```
3. Place `Hotel_bookings_final.csv` in the parent directory (`d:/travclan/`).
4. Run the script:
   ```bash
   python hotel_analysis.py
   ```
   This will generate all outputs in the current directory and zip them into `hotel_bookings_analysis_outputs.zip`.

## Column Mapping
The script automatically standardizes column names:
- `booking_date` <- `booking_date` / `date_of_booking`
- `travel_date` <- `travel_date` / `arrival_date`
- `booking_value` <- `price` / `amount` / `adr`
- `is_canceled` <- `booking_status` (Mapped from 'Canceled'/'Cancelled'/'Refunded')

## Key Outputs
- **Executive Summary**: `summary_report.pdf`
- **Presentation**: `analysis_presentation.pptx`
- **Data Bundle**: `hotel_bookings_analysis_outputs.zip`
