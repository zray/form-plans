# form-plans

Structured training-plan data for the [Form](https://github.com/zray/form) app, hosted publicly so the app can fetch it over plain `raw.githubusercontent.com` with no auth or server.

`plans/*.json` is generated from B&C Endurance Development's training-plan spreadsheets by `xlsx_to_structured_plan.py` — see that script's header comment for the column layout and extraction rules it assumes.

Each session's `target_description` is the workout itself — Core session, and an "Alternative (800/1500)" if the club offered a distinct one, plus location and any same-day note. Potential-race mentions are intentionally dropped: a race note describes an upcoming race members might target, not what that day's workout is, and folding it in has previously caused a race mention to be narrated as if it were the day's planned session.

## Regenerating

```
python3 xlsx_to_structured_plan.py --input-dir ~/path/to/xlsx/archive --output-dir plans
```

Then commit and push `plans/`.
