# Electronics Statistics: Voltage Analyzer

This is a Python application that analyzes voltage readings from a PDF file. It calculates various statistics, displays the data in a user-friendly interface, and generates a PDF report.

## Features

*   Extracts voltage data from tables in PDF files.
*   Calculates a comprehensive set of statistics, including mean, median, mode, standard deviation, and more.
*   Displays data, statistics, and a histogram in a tabbed interface.
*   Generates a PDF report of the analysis (feature in development).

## Setup

To run this application, you need Python 3 and `pipenv`.

1.  **Clone the repository:**
    ```bash
    git clone https://github.com/your-username/electronics-statistics.git
    cd electronics-statistics
    ```

2.  **Install dependencies:**
    This project uses `pipenv` to manage dependencies. To install the required packages, run:
    ```bash
    pipenv install
    ```
    This will create a virtual environment and install the packages listed in the `Pipfile`.

## Usage

1.  **Activate the virtual environment:**
    ```bash
    pipenv shell
    ```

2.  **Run the application:**
    ```bash
    python main.py
    ```

3.  **Use the application:**
    *   Click the "Examinar" (Browse) button to select a PDF file containing voltage readings.
    *   Click the "Procesar" (Process) button to analyze the data.
    *   The results will be displayed in a new window with three tabs:
        *   **Datos (Data):** Shows the raw data extracted from the PDF.
        *   **Estadísticas (Statistics):** Displays the calculated statistics.
        *   **Gráfica (Graph):** Shows a histogram of the voltage distribution.
    *   Click "Generar Reporte" (Generate Report) to create a PDF summary of the analysis (this feature is currently under development).

## Dependencies

*   `PySimpleGUI`: For the graphical user interface.
*   `tabula-py`: For extracting tables from PDF files.
*   `pandas`: For data manipulation and analysis.
*   `matplotlib`: For creating the histogram.
*   `fpdf`: For generating PDF reports.
*   `numpy`: For numerical operations.