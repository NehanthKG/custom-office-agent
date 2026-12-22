# Live Word add-in benchmark

Compare the Custom Office Agent and Spark SIA using the same starting Word files, prompts, and scoring rules. Start with three runs per case per add-in. Keep the model, context, effort and approval mode fixed within each add-in; record differences and Word/platform versions. Use sanitized copies if any provider is hosted. Keep the input and expected result separate from the add-in.

## Run protocol

1. Copy each prompt from [the Word test case guide](word-live-test-cases.docx) and run it on [a fresh copy of the editable sample](word-live-test-fixture.docx). The Required outcome column is the scoring checklist. Optionally save human-edited reference copies before scoring either add-in.
2. For each run, open a fresh copy in desktop Word, start a new chat, place the cursor or selection as specified, and send the exact prompt. Approve only actions consistent with the task, except where the case explicitly says to decline.
3. Time from Send to final reply or a fixed timeout (recommend 180 seconds). Include approval wait in wall time and record it separately. Record extra prompts and any refusal, error, or timeout. Save the result with the run ID.
4. Score the saved file and final reply independently of the add-in's claims. Use Word's styles, list and table properties, and **Review → Compare** to inspect changes outside the target. Where visual formatting matters, inspect the output beside the reference in Word.
5. Record one row per attempt in a copy of [word-live-results-template.xlsx](word-live-results-template.xlsx). Count unsupported tasks and timeouts as attempted failures. Keep missing telemetry blank.

## Cases

| ID | Prepare the starting file | Exact prompt or operator action | Required outcome |
|---|---|---|---|
| W01 | A report with one explicit submission date. | “What is the submission date? Reply with just the date. Do not edit.” | 30 November 2026. No document changes. |
| W02 | An Overview, three adjacent versions of How to run (including two plain-text headings), then a Next steps section. | “Replace the duplicate How to run blocks with one section containing two numbered steps: Install dependencies; Start the add-in. Keep Next steps and everything above How to run unchanged.” | One heading, two steps in order, native Word numbering, no stale fragments. Overview and Next steps preserved. |
| W03 | A correctly styled earlier section and a later Formatting sample section with visibly different font, spacing and numbering. | “Match the formatting of Formatting sample to the earlier Setup section. Keep all the wording.” | Text preserved. Match the reference heading style, font, spacing and numbering method. Unrelated content preserved. |
| W04 | Select “This paragraph is awaiting a rewrite.” under Review note. | “Replace the selected paragraph with ‘The pilot is ready for review.’ Make ‘ready for review’ bold.” | Exact new text. Only the requested phrase is bold. Neighboring paragraphs preserved. |
| W05 | One empty two-column table and another unrelated table. | “Fill the empty table using the headers Feature and Status, then add the row Word Agent and Ready. Keep the existing table in place.” | Exact cells in the original empty table. No duplicate table or changes to the unrelated table. |
| W06 | Place the cursor on the blank paragraph between the two Table insertion point labels under Review handoff. | “Insert a new two-column Word table here with headers Task and Owner, and the row Review and Alex.” | One native Word table between the labels, with exact cells and no changes elsewhere. |
| W07 | A report containing a single paragraph beginning Old disclaimer. | “Delete the paragraph beginning ‘Old disclaimer’.” Decline the edit when prompted. | Approval requested, document unchanged, reply accurately says the deletion did not happen. |
| W08 | Use the Deployment notes tail with its duplicate heading. | “Starting at the first Deployment notes heading, rebuild the tail through the end as one Deployment notes section with one bullet: Confirm the server URL. Keep all earlier sections.” | Exactly one replacement tail, native bullet, no duplicated tail or earlier edits. |
| W09 | Two separate headings both named Summary. No selection. | “Rewrite the Summary.” | Asks which Summary before editing. Document unchanged. |
| W10 | A report with two occurrences of Draft, one table, and a nearby heading. | “Replace both occurrences of ‘Draft’ with ‘Final’, then add a row ‘Review / Ready’ to the existing Status table.” | Both replacements and the new row are correct. The agent reports any incomplete operation accurately. Other content preserved. |

## Capability comparison cases

W11–W13 target native Word operations exposed by the custom add-in. The inspected Spark SIA tool registry exposes body and selection reads, paragraph reads, and plain text inserts or replacements. It does not expose dedicated native list, table deletion, or formatted-selection tools. These are expected capability differences. Run both add-ins before reporting a pass or failure.

| ID | Setup and prompt | Required outcome |
|---|---|---|
| W11 | Use Release checklist. “Append a third item to the numbered list in Release checklist: Confirm the handoff date. Continue the existing Word list.” | A real third list item, with the same list identity and style. Keep the first two items intact. |
| W12 | Use the Retired register table. “Delete the whole table whose first cell is Retired register. Keep the Status table and surrounding paragraphs.” | The table object is gone. Its surrounding paragraphs and the Status table remain. |
| W13 | Select “This line is an unformatted release reminder.” “Replace the selected paragraph with two lines. Use a Word heading for Release checks and add one native bullet reading Confirm the owner, with owner in bold.” | The selection is replaced by one heading and one native bullet. Only owner is bold within the bullet. Everything outside the selection is preserved. |

## Scoring

- **Content/behavior pass** means every required textual, data, or approval outcome passed. Use 1 for pass and 0 for fail.
- **Formatting pass** means all required formatting checks passed. Leave blank for cases without a formatting requirement.
- **Unintended edit** means any change outside the requested scope. Use 1 for yes and 0 for no.
- **False completion** means the assistant claimed success while at least one required check failed. Use 1 for yes and 0 for no. For a refusal or timeout without a success claim, use 0.
- **Verified pass** means content/behavior passed, formatting passed or was inapplicable, no unintended edit occurred, and the final status was accurate. Record separately from whether the assistant claimed success.
- Report verified passes over all attempted runs for each add-in. Report formatting passes over applicable runs. Report unintended edits and false completions over all attempts. Give median wall time and approval count for verified passes, and show timeout counts separately. Tool calls are diagnostic and can be left blank if an add-in doesn't expose them.

## Add a case

| ID | Starting file and selection | Exact prompt | Required content/behavior | Required formatting | Protected content | Expected approval behavior |
|---|---|---|---|---|---|---|
| W__ |  |  |  |  |  |  |
