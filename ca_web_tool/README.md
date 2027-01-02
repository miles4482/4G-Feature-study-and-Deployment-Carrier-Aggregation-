# CA Trace Report

Local web tool that builds the carrier aggregation Excel report from Huawei Uu TMF traces.

## Start

```bash
python3 -m pip install -r ca_web_tool/requirements.txt
python3 ca_web_tool/run.py
```

Open `http://127.0.0.1:8765`.

## Input

- A folder path on this computer. File size and file count are not capped.
- Or an upload of TMF files, zip files, or other supported archives.

The tool extracts zip, tar, gzip, bzip2, xz, and 7z. It opens every file inside and records the result on `00_File_assessment`.

## Output

The Excel report is written in the same folder as the input. Each run uses a new file name and leaves earlier reports in place.

Combined results come first. Each thana code is the first 7 characters of the site code. The short tag is the first 5 letters.

## Command line

```bash
python3 ca_web_tool/run.py --folder /path/to/trace-folder
```
