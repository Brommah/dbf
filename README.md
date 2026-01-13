# DBF to XLSX Converter

A web application for converting dBASE (DBF) files to Excel (XLSX) format.

## Features

- **Drag & Drop Upload**: Simply drag your DBF file onto the page
- **Multiple Encoding Support**: Handle files with various character encodings
- **Auto-Formatted Output**: Excel files include styled headers, auto-sized columns, and frozen header rows
- **Supports Multiple Formats**: dBASE III, IV, and Visual FoxPro files

## Installation

1. **Create a virtual environment** (recommended):
   ```bash
   python -m venv venv
   source venv/bin/activate  # On Windows: venv\Scripts\activate
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

1. **Start the server**:
   ```bash
   python app.py
   ```

2. **Open your browser** and navigate to:
   ```
   http://localhost:5000
   ```

3. **Upload a DBF file** by dragging it onto the drop zone or clicking to browse.

4. **Select the encoding** if your file uses a specific character encoding.

5. **Click "Convert to Excel"** and your XLSX file will download automatically.

## Supported Encodings

- Latin-1 (Western European) - Default
- UTF-8
- Windows-1252
- DOS Latin 1 (CP850)
- ISO-8859-1

## Project Structure

```
├── app.py              # Flask application
├── converter.py        # DBF to XLSX conversion logic
├── templates/
│   └── index.html      # Web interface
├── static/
│   └── style.css       # Styling
├── requirements.txt    # Python dependencies
└── README.md           # This file
```

## API

### `POST /convert`

Upload a DBF file and receive an XLSX file.

**Parameters:**
- `file`: The DBF file (multipart/form-data)
- `encoding`: Character encoding (optional, default: `latin-1`)

**Response:**
- Success: XLSX file download
- Error: JSON with `error` message

## License

MIT
