## ppt_doc_2_pdf
![coverage](https://img.shields.io/badge/dynamic/json?url=https%3A%2F%2Fraw.githubusercontent.com%2Ffcasalen%2Fppt_doc_2_pdf%2Frefs%2Fheads%2Fmain%2Fcoverage_state.json&query=%24.totals.percent_covered_display&suffix=%25&label=coverage
)
![versions](https://img.shields.io/badge/python-3.11+-blue)
[![license](https://img.shields.io/badge/license-MIT-green)](./LICENSE)

Convert PowerPoint and Word documents to PDF format using Microsoft Office or LibreOffice.

## Requirements
- Either Microsoft Office or LibreOffice must be installed on the system.
- Default printer should be set to "Microsoft Print to PDF" for Windows users.

## Installation
Clone the repository and install the package:

```bash
pip install .
```

## Usage Examples
```python
from ppt_doc_2_pdf import convert

# to specify output folder and filename
convert("presentation.pptx", output_folder="pdfs", output_filename="presentation")

# to create the pdf file in the same folder with the same name as the input file
convert("presentation.pptx")
```

## Notes
It's recommended to have the latest version of Microsoft Office or LibreOffice installed for better compatibility and performance. The library will automatically detect which office suite is available and use it for conversion. If both are available, it will prioritize LibreOffice for better cross-platform support.

## Development
Feel free to contribute! Fork the repository, make your changes, and submit a pull request.

Run the following commands to set up pre-commit hooks for code quality and security checks and to check for any secrets in the codebase before committing.

```bash
pre-commit install
detect-secrets scan > .secrets.baseline
```
