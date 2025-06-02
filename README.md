Overview
This tool is designed to automate the extraction and summarization of data from a collection of .xml files 
related to HANA system performance. It processes each file, applies logic to evaluate key metrics, and generates 
a structured Excel summary for reporting and analysis.

What It Does
- Scans all files and folders which are adjacent to the program file for .xml files
- Parses each XML file to extract system ID, database name, part number, and unit counters
- Applies logic to determine which units are measured by all time max or by monthly max and chooses appropriate counter values
- Aggregates data from all XML files into a formatted excel file titled "HANA Summary.xlsx"

How to Use It
  1. Place the .exe (or testing .py) file either within, or adjacent to a folder containing XML files
  2. Run the program (by double clicking)
  3. All XML files will be scanned and aggregated, including subfolders
  4. Black dialouge window will appear with a completion message
  5. The summary Excel file will be saved in the same folder as the .exe file.
 
Future Plans
- Add GUI functionality to select a folder manually rather than running based on file location
- Execute script within Excel using a VBA macro to import the data directly to an ELP
