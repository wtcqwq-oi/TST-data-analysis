# Readme

Last Updated: January 11

## Updates

- Built GitHub Pages for the project.

- Developed `excel_trans_to_csv.py`, a script that converts a batch of Excel files into `.txt` files. This allows the data to be processed and analyzed using `.cpp` programs.

## Approach

1. Convert Excel files to text files.
2. Use C++ programs to analyze the text data.
3. Save analysis results in `.csv` format.
4. Convert `.csv` files to `.xlsx` for better readability and presentation.

## Implementation Details

### Converting Excel Files to Text Files

A straightforward approach would be to convert Excel files to CSV format and use commas to separate columns. However, this can lead to issues if commas—especially half-width commas—also appear within the cell content (e.g., in questions or descriptions). To avoid collisions, the converter uses `\x1F` (the unit separator in ASCII) as the column delimiter. This invisible character reliably separates columns without interfering with the actual content.