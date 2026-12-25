# Training Evaluation Kit

A lightweight, no-server tool to evaluate a training programme and follow up three months later. Questions and results live in a Google Sheet; participants answer from a mobile-friendly web page in **English, Arabic (right-to-left) and French**.

Built with Google Apps Script. Free to run, nothing to host, no personal data collected.

## What it does

- **End-of-training questionnaire**: Likert scales, a 0–10 recommendation score (NPS), multiple choice and free text, grouped by module.
- **3-month follow-up questionnaire**: measures what participants actually applied, not just satisfaction.
- **Editable by non-technical staff**: questions, languages, wording and open/closed status are plain cells in the Sheet.
- **Results**: raw responses, an auto-generated summary and comments tab, and a dashboard tab with KPIs and charts.

## Quick start

1. Create an empty Google Sheet and open **Extensions > Apps Script**.
2. Replace the content with [`Code.gs`](Code.gs) and save.
3. **Deploy > New deployment > Web app** (Execute as: *Me*, Access: *Anyone*), then authorize.
4. Open the web app URL. The `Config`, `Questions` and `Responses` tabs are created automatically with a sample questionnaire.
5. Add `?form=followup` to the URL for the follow-up questionnaire (enable it with `status_followup = open` in `Config`).

French installation guide: [`docs/GUIDE_fr.md`](docs/GUIDE_fr.md).

## How it works

| Part | Role |
|---|---|
| `Config` tab | Titles, intro texts, languages, open/closed status per questionnaire |
| `Questions` tab | One row per question: form, id, type (`likert`, `nps`, `choice`, `text`), required, texts in 3 languages |
| `Responses` tab | One row per submission, one column per question id |
| `Summary`, `Comments`, `Dashboard` tabs | Generated from the **Evaluation** menu |

The participant page is embedded in `Code.gs` and talks to the script with `google.script.run`. Answers are validated server-side before being written.

## Limitations

- No login: a person can submit more than once. Share the link only with participants and close the questionnaire when the period ends.
- Summary and dashboard are refreshed manually from the menu.
- Code changes require publishing a new deployment version.
- First version: tested manually on a single deployment. Review it before relying on it for important decisions.
- Sample questions are examples; adapt them to your programme.

## License

MIT, see [`LICENSE`](LICENSE).
