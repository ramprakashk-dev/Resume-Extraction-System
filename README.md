# Resume Extraction System

This Python command-line application reads a folder of plain-text resumes and sends each resume to OpenAI for structured extraction. It saves the full API response and extracted fields as JSON, then writes Excel workbooks for successful records and errors. Each extracted value has a companion explanation to help reviewers check it against the resume.

**Before running a batch**, check the input folder. The default is `data/new_resumes/`, which contains four tracked files. Running the program sends the full text of each readable, nonblank resume to the API and may incur charges. Use only data you are authorized to share. The repository ignores `.env`, but the default input and output folders are visible to Git. Review staged files before committing.

## Quick start

Run all commands from the directory containing [main.py](main.py). The program resolves the configuration and default data paths from the working directory.

### 1. Set up Python

Use a recent Python installation with pip and venv. The repository does not pin Python or package versions. These PowerShell commands create a local environment and use its interpreter directly.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install openai "pydantic>=2" python-dotenv PyYAML pandas openpyxl
```

On macOS or Linux, create the environment with `python3 -m venv .venv` and use `.venv/bin/python` in place of `.\.venv\Scripts\python.exe` for installation and execution.

The OpenAI SDK must expose `client.chat.completions.parse`. Pydantic defines the response schema, python-dotenv loads environment variables, PyYAML reads configuration, and pandas uses an Excel writer such as openpyxl to export workbooks.

### 2. Configure credentials

Set `OPENAI_API_KEY` in your environment or add this line to a local `.env` file beside `main.py`. Replace the placeholder with your key.

```dotenv
OPENAI_API_KEY=your_api_key_here
```

Keep the key out of YAML. The `llm.api_key` setting names the environment variable that holds it. Confirm that your account can use the configured model with structured responses.

### 3. Try one synthetic resume

For an isolated first run, create a folder named `data/demo/` and save the following as `data/demo/DEMO001.txt` in UTF-8.

```text
Alex Example
alex@example.com | +1 202 555 0142 | Austin, TX
Data Analyst at Example Company, January 2022 to December 2024
Total experience: 3 years in data analysis
Education: Bachelor's Degree in Statistics
Notice period: 30 days
```

In [config/config.yaml](config/config.yaml), change the existing `input.source_path` to `data/demo`. Leave the other settings in place. Run the following command with network access.

```powershell
.\.venv\Scripts\python.exe main.py
```

Check the console for the run ID. A successful test should report one successful resume and zero failures. Open `model_parsed_response/DEMO001_parsed.json` and check the email and notice period against the sample. The corresponding results workbook should contain one row with `cand_id` equal to `DEMO001`.

When ready, point `input.source_path` at your batch folder. Each run processes all matching files again, including previously successful ones.

## Input and configuration

Use one nonblank UTF-8 `.txt` file per candidate. The processor sorts the files matching `*.txt` directly inside the source folder and processes them sequentially. It skips subfolders and other formats. Convert PDF, DOCX, and scanned resumes to text before running the pipeline.

The filename without its last extension becomes the candidate ID. For example, `CAND008.txt` produces `CAND008`. Use distinct IDs across batches if you want to retain earlier JSON files.

| YAML key | Repository default | Purpose |
| --- | --- | --- |
| `application.name` | `resume_extraction` | Metadata currently unused by the pipeline |
| `input.source_path` | `data/new_resumes` | Folder to scan. The separate `data/resumes` folder is processed only when selected |
| `output.output_path` | `results` | Excel workbooks and Markdown log |
| `output.raw_response` | `model_raw_response` | Full API responses |
| `output.parsed_response` | `model_parsed_response` | Extracted candidate records |
| `llm.api_key` | `OPENAI_API_KEY` | Environment variable name |
| `llm.provider` | `openai` | Label recorded in the log. The code always creates an OpenAI client |
| `llm.model` | `gpt-5.4-mini` | Model passed to the API |
| `retry.max_attempts` | `3` | Maximum application attempts per resume, including the first |
| `retry.initial_delay` | `2` | Initial delay setting in seconds |
| `retry.max_delay` | `30` | Intended delay cap in seconds. See retry behavior below |

The program creates all three output directories independently. Changing `output.output_path` leaves both JSON destinations unchanged.

## Extracted fields

[ScreenResume](src/models.py) requires ten values and ten string explanations. The explanation key normally adds `_reasoning` to the field name. The relevant experience field has a spelling exception shown below.

| Field | Type | Meaning |
| --- | --- | --- |
| `name` | string | Candidate name |
| `email` | string | Email address |
| `phone` | string | Phone number |
| `current_location` | string | Current location |
| `total_experience` | float | Total work experience excluding gaps, with 0.0 for freshers |
| `releant_experience` | float | Technical experience excluding gaps, including engineering, analytics, data science, business analysis, and product management |
| `current_job_title` | string | Current or most recent job title |
| `current_company` | string | Current or most recent employer |
| `highest_education` | enum | Bachelor's Degree, Master's Degree, Doctorate, Diploma, Other, or Not Specified |
| `notice_period` | integer | Notice period in days |

Use the exact key `releant_experience` when reading the exported data. Its explanation is spelled `relevant_experience_reasoning`. The schema does not specify a unit for the experience values, so verify the explanations before comparing records.

The [prompt](src/prompt_builder.py) asks the model to use only resume evidence and return `Not Available` for missing information. Numeric fields and the education enum cannot accept that string. Review incomplete records carefully. A schema-valid response can still contain unsupported values.

## Output files and run status

The run ID uses local time in `YYYYMMDD_HHMMSS` format. For a candidate named `CAND008.txt`, the default destinations are as follows.

| File | Contents |
| --- | --- |
| `model_raw_response/CAND008_raw.json` | Serialized API response, including response metadata and choices |
| `model_parsed_response/CAND008_parsed.json` | Extracted values and explanations. The candidate ID is in the filename |
| `results/results_<run_id>.xlsx` | One row per successful resume, including the added `cand_id` column |
| `results/errors_<run_id>.xlsx` | One row per failed resume with `candidate_id` and `error` |
| `results/logs_<run_id>.md` | Run ID, date, provider, model, counts, elapsed minutes, and export status |

**Check the failed count even when the log says `successful`.** The status describes whether Excel export completed. Every candidate can fail while the workbooks still export successfully. A workbook with no records may be blank, including the header row.

JSON filenames omit the run ID. Reruns overwrite files with the same candidate ID, and a failed attempt can leave files from a previous run in place. Use the current workbooks to identify which candidates succeeded. Archive JSON files before rerunning if you need a history.

## Failure handling and troubleshooting

- **No resume files are found!** Check the working directory, source path, and file extensions. An empty or missing source folder stops the run before workbook and log creation.
- **A single candidate fails.** The processor records the exception and continues with the next file. Check the errors workbook for empty files, decoding errors, API failures, refusals, or missing parsed responses.
- **Transient API errors.** [retry_handler.py](src/retry_handler.py) retries rate limits, connection errors, timeouts, and internal server errors. With the defaults, the application waits 1 second and then 2 seconds. The current expression repeats a tuple before taking its minimum, so the configured initial delay does not scale the wait as intended.
- **Excel export fails.** Check write permissions, available Excel writer packages, and whether the destination is locked. The two exports share one error handler, so a failure writing results also skips the errors workbook. Check the console and any JSON files already written.
- **Automation reports success despite an error.** The entry point catches pipeline exceptions and prints `Pipeline Failed` without explicitly returning a failing exit code. Check for a fresh log, its status, and the candidate counts before consuming results.

## Code map

| Module | Responsibility |
| --- | --- |
| [main.py](main.py) and [config_loader.py](src/config_loader.py) | Read YAML, load credentials, initialize the client, and start processing |
| [processor.py](src/processor.py) | Discover files, coordinate each extraction, collect failures, and summarize the run |
| [data_loader.py](src/data_loader.py) | Check file existence, extension, encoding, and nonblank content |
| [prompt_builder.py](src/prompt_builder.py) and [models.py](src/models.py) | Define extraction instructions and the Pydantic schema |
| [llm_client.py](src/llm_client.py) and [retry_handler.py](src/retry_handler.py) | Request structured responses, check refusals and parsed content, and retry selected errors |
| [data_saver.py](src/data_saver.py) | Write JSON, Excel workbooks, and Markdown logs |

## License

Released under the [MIT License](LICENSE).
