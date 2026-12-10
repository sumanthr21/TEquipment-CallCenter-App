Private DATA repo for the call centre master. Put the workbook here with this exact name:
  master/Call_Centre_Report_Master.xlsx
The Streamlit app commits the updated master here and archives each day's EOD files under eod/processed/.
The weekly "Squash history" workflow keeps this repo small (the master is ~20 MB per daily update).
