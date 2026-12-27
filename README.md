# 12twenty Automation Manager

A local dashboard that runs repetitive 12twenty admin edits from an Excel sheet, one row at a time, with a dry run before anything is saved.

I built it while working in a university career management office. Fixing tags by hand means opening employer profiles and job postings one at a time. With this you pick a task and a workbook, check a dry run, and let it work through the rows.

![The dashboard before a run](docs/dashboard.png)

*The dashboard before a run.*

**This is a cleaned public copy.** Every employer, posting and workbook here is made up. It has no real records, logins or school links. It is not affiliated with or endorsed by 12twenty.

## Try it without an account

You need Python 3.10 or newer.

```bash
python -m pip install -r requirements.txt
python -m playwright install chromium
python demo/run_demo.py
```

This opens the dashboard next to a small stand-in website with the same page structure the scripts expect. Pick a task and the matching `Sample - ...` workbook, then press Start. Each demo launch resets the samples.

| Task | Sample workbook |
| --- | --- |
| Update Job Functions | `Sample - Job Functions.xlsx` |
| Past Data Tags, job postings | `Sample - Past Data Tags.xlsx` |
| Real Estate Industry, employers | `Sample - Real Estate Employers.xlsx` |
| Real Estate Industry, job postings | `Sample - Real Estate Postings.xlsx` |

## How it works

1. `app.py` serves the dashboard on `127.0.0.1` using only the Python standard library.
2. Pressing Start launches one script from `library/scripts/` as a separate process.
3. The script reads the workbook with openpyxl and controls an already signed-in Chrome window through Playwright, so it never handles a password.
4. The dashboard reads the script's output and turns it into progress, counts and recent results.

## Safeguards

- Dry run is the default. Live mode asks for confirmation first.
- Live mode copies the workbook to a backup before changing it, then records the result of each row.
- Company matches must be exact or have one clear candidate. Ambiguous matches go to manual review.
- If two rows ask for different values on the same posting, neither is applied.
- Job function and past data edits only touch postings marked Application Closed.
- Stop finishes the current row before ending the run.

## Tests

```bash
python -m unittest discover -s tests
```

The tests cover matching rules, conflicting rows, duplicate handling, edit links, workbook saving and safe stop.

## Using it with a real site

Set `TWELVETWENTY_BASE_URL` to your own admin address, and only use it where you are authorized to make these edits. Edit the sample student group table in `AddStudentGroupPastDataTagsToJobListings.py` first. The "Open 12twenty Chrome" button currently looks for Chrome on Windows.
