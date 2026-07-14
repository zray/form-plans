# form-plans

Structured training-plan data for the [Form](https://github.com/zray/form) app, hosted publicly so the app can fetch it over plain `raw.githubusercontent.com` with no auth or server.

`plans/*.json` is generated from B&C Endurance Development's training-plan spreadsheets by `xlsx_to_structured_plan.py` — see that script's header comment for the column layout and extraction rules it assumes.

## Regenerating

```
python3 xlsx_to_structured_plan.py --input-dir ~/path/to/xlsx/archive --output-dir plans
```

Then commit and push `plans/`.
