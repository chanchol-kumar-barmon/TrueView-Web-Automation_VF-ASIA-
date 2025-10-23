# Intelligent Web Automation for TrueView (Python + Selenium)

## Overview

This Python script automates the complex and time-consuming process of entering fabric inspection data from an Excel sheet into the 'TrueView' web portal, a common task in the garments Quality Control (QC) process. It goes beyond simple data entry by incorporating intelligent matching logic and handling complex scenarios.

## Key Features

* **Intelligent Matching:** Uses configurable alias maps (stored in `config.json`) to accurately match fabric codes and colors between the Excel sheet and the web portal, even with slight variations in naming conventions.
* **Quantity Sum Matching:** Intelligently finds and selects multiple empty rows ('slots') on the web page whose 'Shipped Quantity' sums up to match the 'Received Qty' from a single Excel row, handling scenarios where large orders are split online.
* **Advanced Defect Logic:** Parses the "Reason for Fail" comment in the Excel sheet and automatically selects the corresponding defect reason from the dropdown menu on the web portal based on a predefined priority list (configured in `config.json`).
* **Automated Date Calculation:** Calculates and inputs relevant dates (e.g., Inspection Date based on Arrival Date, handling weekends).
* **Dynamic Data Input:** Uses JavaScript execution (`execute_script`) via Selenium for reliable data entry into the Handsontable structure used by the portal.
* **Multi-Link & Multi-Buyer Handling:** Reads buyer-specific links from `config.json` and processes data efficiently across multiple web pages/links.
* **User Feedback:** Automatically color-codes the processed rows in the source Excel file (using `xlwings`) to indicate Success (Green), Skipped (Blue), or Failed (Yellow) status.
* **Robust Error Handling & Logging:** Includes auto-retry mechanisms and detailed logging (`log.txt`) for easier troubleshooting.
* **Headless Mode Option:** Can run with or without showing the browser window.

## Technologies Used

* **Python 3**
* **Selenium:** For web browser automation.
* **Pandas:** For reading and managing data from the Excel file.
* **Xlwings:** For interacting with the Excel file (reading visible rows, color-coding).
* **JSON:** For configuration management (paths, mappings, rules, links).
* **Standard Libraries:** `re`, `datetime`, `itertools`, `concurrent.futures`.

*(This project demonstrates advanced web automation techniques, complex logic implementation, and efficient data handling tailored to a specific industry platform.)*
