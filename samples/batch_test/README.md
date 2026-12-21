# Batch test folder

Run the whole folder with:

```powershell
python sds_flagger.py samples\batch_test
```

Files that are here on purpose to test error handling (each should show as
FAILED in the summary, without stopping the batch):

- `broken.pdf`: a text file renamed to .pdf
- `empty.pdf`: a 0-byte file
- `not_an_sds.pdf`: a made-up homework sheet, a real PDF that isn't an SDS

Add real SDS PDFs here, downloaded straight from the supplier's "SDS" link
(not re-saved with Print to PDF).
