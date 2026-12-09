# Audio Indexer

Audio Indexer is a Python utility that searches a folder and all its subfolders for supported audio files, then exports a searchable Excel inventory.

For each audio file found, the generated workbook contains:

- File name
- Parent folder name
- Full file path

## Supported formats

- MP3 (`.mp3`)
- WAV (`.wav`)
- AAC (`.aac`)
- FLAC (`.flac`)
- OGG (`.ogg`)
- M4A (`.m4a`)

## Requirements

- Python 3.14 or newer
- The `openpyxl` package

## Installation

Clone the repository and enter the project directory:

```powershell
git clone <repository-url>
cd audio
```

Create a virtual environment:

```powershell
python -m venv .venv
```

Activate it on Windows:

```powershell
.venv\Scripts\Activate.ps1
```

Install the dependency:

```powershell
python -m pip install openpyxl
```

## Configuration

Before running the script, update these values in `extract.py`:

```python
audio_folder = r"E:\ExampleFolder\Music"
output_excel = "audio_file_names.xlsx"
```

- `audio_folder`: The folder to scan. Subfolders are included automatically.
- `output_excel`: The name or path of the workbook to create.

For example:

```python
audio_folder = r"C:\Users\YourName\Music"
output_excel = r"C:\Users\YourName\Desktop\audio_inventory.xlsx"
```

## Usage

Run the script from the project directory:

```powershell
python extract.py
```

The script recursively searches the configured folder and creates the Excel workbook in the configured location.

## Output

The generated workbook is named `audio_file_names.xlsx` by default. It contains a worksheet named **Audio Files** with the following columns:

| File Name | Folder | Full Path |
|---|---|---|
| song.mp3 | Albums | E:\Music\Albums\song.mp3 |
| recording.wav | Recordings | E:\Music\Recordings\recording.wav |

## Example

If `E:\Explorer\MAYUNDO` contains:

```text
MAYUNDO\
|-- music\
|   |-- track01.mp3
|   `-- track02.flac
`-- recordings\
    `-- interview.wav
```

The workbook will include three rows, each with the file name, its immediate parent folder, and complete path.

## Notes

- The scan is recursive and includes all subfolders.
- File extensions are matched without regard to capitalization.
- Existing files with the same output name may be replaced when the script runs.