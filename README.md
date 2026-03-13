# Production vs. Consumption Reconciliation Tool

This desktop application automates the reconciliation of manufacturing data by comparing production delivery (tesellüm) and raw material consumption (tüketim) records. It is designed to process complex Excel exports, apply specific material multipliers, and generate a summarized comparison matrix for operational analysis.

##  Features
* **Custom Unit Conversions:** Automatically maps and applies specific multiplier factors to different material codes to standardize quantities.
* **Data Aggregation:** Utilizes Pandas `groupby` functions to summarize data based on Order (Sipariş) and Material (Malzeme) IDs.
* **Automated Excel Export:** Reads multi-sheet input files and exports the processed data into cleanly separated "Delivery" and "Consumption" sheets in a new Excel file.
* **Graphical User Interface:** Features a Tkinter-based GUI with English labels, allowing end-users to easily select input/output directories and run the process without coding knowledge.

##  Technologies Used
* **Python**
* **Pandas:** For data merging, mapping, and groupby operations.
* **Openpyxl:** For reading from and writing to Excel files.
* **Tkinter:** For building the interactive desktop interface.

##  How to Run
1. Clone this repository to your computer.
2. Install the necessary Python libraries:
   ```bash
   pip install pandas openpyxl
3. Run the application script:
   ```bash
   python revize.py
4. Use the interface to select your input Excel file (containing delivery and consumption data) and define the output save location.
