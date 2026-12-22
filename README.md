# excel-decide

`=DECIDE(text, question)` for Excel on a Mac, plus `DECIDE_CHOICE` and `DECIDE_SCORE`, using a System 1 model that runs on your own machine.

A System 1 model doesn't write anything back. It reads some text and returns the probability (0 to 1) that the answer to a yes/no question is yes. In a spreadsheet that means every row of free text (an email, a chat message, a call transcript, a survey comment) gets a number you can average, chart, filter and total like any other column.

| A (text) | `=DECIDE(A2, "Is the person frustrated or unhappy with the service?")` |
|---|---|
| This is the third time I have chased this. Can someone please actually look at it? | 0.98 |
| Thanks for fixing the printer so fast yesterday, much appreciated. | 0.01 |

There are three formulas, one for each kind of question the model answers:

| Formula | Question | Returns |
|---|---|---|
| `=DECIDE(A2, "Is this a complaint?")` | Yes or no | The probability that the answer is yes, 0 to 1 |
| `=DECIDE_CHOICE(A2, "Which team should deal with this message?", "Hardware, Software, Access, Customer care")` | Which of these fits best | The option it picked, as text |
| `=DECIDE_SCORE(A2, "How frustrated is the person?", "Not at all, Slightly, Moderately, Very, Extremely")+1` | Where on this scale | A number that can fall between levels. The first level is 0, so the `+1` makes five levels read as 1 to 5 |

This repo connects Excel to [Decider for Mac](https://pplx.ai/decider-for-mac), Perplexity's menu-bar app that runs their open `pplx-decider-flash-v1.2` model (4B parameters, Apache 2.0) locally and serves it at `http://127.0.0.1:8080`. The text is scored on your Mac; there's no API key and no per-call cost.

Most of what tells you how a service is really going sits in what people already write and say while they're getting help, the emails, chats and call transcripts, rather than in surveys that ask a fraction of them for an opinion after the event; nobody can read all of that consistently at volume. You can do it with a large language model, in a way, but a System 1 model opens it up at a far bigger scale and a much lower cost, which lets you focus on what needs attention when you don't have endless resources. There's a lot more you can do with these models, but this repo is here to make it easy to try one: download Decider, install a small helper, import one VBA module and point it at your own data on your own laptop.

> Not affiliated with Perplexity. The examples use synthetic data. There's a short write-up at [kierancharnock.ai/projects/excel-decide](https://kierancharnock.ai/projects/excel-decide/).

## Requirements

- A Mac with Apple silicon (M1 or later), macOS 13 or later, 16 GB of memory and about 6 GB of free disk (Decider's requirements, from [Perplexity's docs](https://pplx.ai/decider-for-mac)).
- Microsoft Excel for Mac (tested on 16.115).

## Setup

### 1. Install Decider for Mac

1. Download `Decider.dmg` from **<https://pplx.ai/decider-for-mac>** and drag Decider to Applications.
2. Open it. It lives in the menu bar, not the Dock, and downloads the model (about 5.8 GB) on first launch. If it asks for a Hugging Face token, paste one with read access.
3. Wait until the menu shows **Ready**.
4. Check it answers:

   ```
   curl -s http://127.0.0.1:8080/v1/decisions -H 'Content-Type: application/json' -d '{"model":"pplx-decider-flash-v1.2","state":"The kettle has just finished boiling.","questions":{"q":{"type":"noul","instructions":"Is the water in the kettle hot?"}}}'
   ```

   You should see `"noul":0.99...`.

Two settings in Decider's menu are worth checking. **Allow Network Access** shares the API with every device on your network, with no password, so keep it **off** (on the version tested here it was on after install); **Start at Login** is worth turning on if you'll use `DECIDE` regularly.

### 2. Install the helper

Excel's macros run in a sandbox and can't make network calls. The supported way out is a small AppleScript in Excel's own scripts folder, which `DECIDE` calls through `AppleScriptTask`. Read [`helper/DecideHelper.applescript`](helper/DecideHelper.applescript) first (it's 15 lines), then:

```
git clone https://github.com/KieranC25/excel-decide.git
cd excel-decide
./helper/install.sh
```

This compiles the script into `~/Library/Application Scripts/com.microsoft.Excel/DecideHelper.scpt`.

### 3. Add `DECIDE` to Excel

1. In Excel, open **Tools > Macro > Visual Basic Editor**.
2. Click your workbook's **VBAProject** in the left pane, then **File > Import File...** and choose [`DecideUDF.bas`](DecideUDF.bas).
3. **Debug > Compile VBAProject**. No message means it compiled.
4. Save the workbook as **Excel Macro-Enabled Workbook (.xlsm)**.

If the workbook already has a **DecideUDF** module, right-click it and choose **Remove** before you import, because two copies in one workbook clash.

To have `DECIDE` in every workbook instead, save a workbook containing the module as **Excel Add-in (.xlam)**, then tick it under **Tools > Excel Add-ins...** (use **Browse...** if it isn't listed).

### 4. Try it

```
=DECIDE("The kettle has just finished boiling.", "Is the water in the kettle hot?")
```

should return about 0.99. If macOS asks whether Microsoft Excel may run DecideHelper, allow it; deny anything else.

## Using it

- `DECIDE(state, question)` takes text or a single cell for each argument and returns a probability from 0 to 1. Put the question in a header cell and fill across and down: `=DECIDE($A2, B$1)`.
- **The wording of the question matters.** Ask about what the text says, as explicitly as you can. In the service desk example, asking about "the new self-service portal" scored most messages that just said "the portal" below 0.5; "Does the message mention the portal?" got them all.
- For `DECIDE_CHOICE` (2 to 50 options) and `DECIDE_SCORE` (2 to 10 levels, lowest first), the list (up to 8,000 characters in total) is text separated by commas, or a range with one per cell, such as `$H$2:$H$6`. Use a range if an option has a comma in it or the list is long (Excel limits text typed into a formula to 255 characters), and use words rather than numbers or dates as options.
- `DECIDE_CHOICE` always picks one, even if nothing fits, so include an option like "Other". If more than one can be true of the same text, ask a yes/no question for each instead.
- Pick a threshold and build on it: `=COUNTIF(B:B, ">0.5")`, `=SUMIFS(Amount, B:B, ">0.7")`, `=AVERAGEIFS(B:B, Week, 7)`.
- **Ask a few small, plain questions rather than one big one, and keep the rules in the spreadsheet.** You can then see which answer drove each result, and change a rule without rewording a question. With "Is this a complaint?" in B and "Does the person describe a problem that has not been fixed yet?" in C:

  ```
  =IF(AND(B2>0.5,C2>0.5),"Action now",IF(B2>0.5,"Learn from it",IF(C2>0.5,"Follow up","No action")))
  ```

- **Ask what should happen next, then sort.** `=DECIDE_CHOICE(A2, "What does this person need next?", "A personal call, A fix, A request completed, An answer, An apology, Nothing")` picks up ordinary requests as well as complaints. Group by the answer, sort each group by a `DECIDE_SCORE` for frustration, and you have somewhere to start. Treat it as a suggestion; a person still decides, and in real life you'd weigh up other things too, such as impact and urgency.
- The text can be a one-line message, a full email, a chat or a call transcript. The helper has been tested with 32,000 characters; an Excel cell holds up to 32,767.
- One question per cell. Perplexity recommends one question per request for this model, and that's what `DECIDE` sends.
- Blank text returns an empty cell. Numbers, dates and TRUE/FALSE are sent as text in a fixed format (computed dates arrive as numbers, so wrap them: `TEXT(TODAY(),"yyyy-mm-dd")`).
- Results are cached for each exact text, question and list of options, so recalculating doesn't call the model again. The cache lasts until Excel closes, holds up to 20,000 answers, and never stores errors. Run the macro `DECIDE_CLEAR_CACHE` to empty it and recalculate everything.
- Speed: about 55 ms of model time per new answer (measured on an M5 Max), plus the helper's start-up for each cell. The first call after Decider has been idle takes a couple of seconds while the model loads.

## Examples

Each score is a live `=DECIDE` formula, so the workbook needs `DECIDE` available. With the add-in installed, just open it. Otherwise:

1. Open the example and use **File > Save As...** to save a copy as **Excel Macro-Enabled Workbook (.xlsm)**. An `.xlsx` can't keep a macro, so the copy has to be `.xlsm`.
2. Import `DecideUDF.bas` into that copy (**Tools > Macro > Visual Basic Editor**, select its VBAProject, **File > Import File...**).
3. Run the macro `DECIDE_CLEAR_CACHE` (**Tools > Macro > Macros...**) to recalculate every cell. Repeated text is only sent to the model once, so the service desk example makes 66 calls for its 240 cells.

All the data is synthetic.

| Workbook | What it shows | What we got (Decider, Dec 2026) |
|---|---|---|
| [`service-desk-trend.xlsx`](examples/service-desk-trend.xlsx) | Twelve weeks of service desk emails, chats and call snippets (120 rows), each asked whether the person is frustrated and whether it mentions a new portal. A weekly sheet averages them with `AVERAGEIFS` and charts the trend. | Average frustration around 0.22 for five weeks, 0.69 in week 7 after the portal launch, 0.12 by week 11; frustration in portal messages fell from 0.96 to 0.02 by week 12. Both questions matched the intended labels on all 120 rows. The dip is planted, so this shows the mechanism, not accuracy. |
| [`staff-survey-comments.xlsx`](examples/staff-survey-comments.xlsx) | Twenty survey comments with three questions (workload, leaving, own manager) next to a keyword `SEARCH` formula for comparison. | `DECIDE` flagged all 7 workload complaints; the keyword rule (workload, stress, overworked, burnout) found 1 and wrongly flagged "No complaints about workload this year". |
| [`credit-card-statement.xlsx`](examples/credit-card-statement.xlsx) | A month of card statement lines asked whether each is a subscription, eating out or travel, with `SUMIFS` totals underneath. | The seven subscriptions scored 0.72 or higher and nothing else went above 0.56; the subscription total came to £82.93 a month. |

The "what we got" figures came from sending the same requests straight to Decider's API; Excel sends the same request through the helper, so it should show the same scores.

## Troubleshooting

| Result | Meaning / fix |
|---|---|
| `#NAME?` | `DECIDE` isn't loaded in this workbook: import `DecideUDF.bas` or tick the add-in. After fixing a compile error, re-enter the formula (F2, Enter) so Excel recalculates it. |
| `#DECIDE: helper call failed (<number>: <description>) - see README` | `DecideHelper.scpt` isn't in `~/Library/Application Scripts/com.microsoft.Excel/` (run `./helper/install.sh`, restart Excel), or macOS blocked the call. |
| `#DECIDE: Decider not reachable - is Decider for Mac running? (...)` | Start Decider and wait for **Ready**. The text in brackets is curl's message. |
| `#DECIDE: Decider not reachable - is Decider for Mac running? (bad body)` | Decider is fine; the helper refused a request that didn't start with `{`. `DECIDE` never sends one, so something else called the helper. |
| `#DECIDE: give at least two ...`, `too many ...` or `... are too long` | The list of options or levels needs changing. Nothing was sent to Decider. |
| `#DECIDE: <message>` | Any other message: Decider rejected the request; this is its message, cut at 200 characters. |
| `#DECIDE: unexpected response: ...` | The reply had no usable answer. Not cached, so it retries on the next recalculation. |
| `#DECIDE: Mac only` | The module was opened in Windows Excel. |
| `#VALUE!` | An input held an error value, the text or question was a range of more than one cell, or the options were an array or a range of more than 1,000 cells. |
| Empty result | The text or the question was blank. |

## Security and privacy

- Be careful with any macro you download, this one included. Read `DecideUDF.bas` and the helper script before you import or run them, or ask whichever LLM you use to explain what they do.
- The helper only ever sends to `http://127.0.0.1:8080/v1/decisions`; the address is fixed in the script, not passed in from Excel. It refuses anything that doesn't start with `{`, and runs curl with `--data-raw`, `-q` and `--noproxy '*'`, so a request can't make curl read a file, pick up a `~/.curlrc` or go through a proxy.
- Cell text reaches the shell only through AppleScript's `quoted form of`. `tests/test_helper.sh` checks this with text containing `$(...)`, backticks and `;`.
- Any macro-enabled workbook can call the helper once it's installed (the same thing `DECIDE` does), so only enable macros in workbooks you trust.
- On a company-managed Mac, Office starting `curl` is the kind of thing endpoint security tools flag, and many organisations block macros. Check with your IT or security team before using it at work.
- Decider's own data handling is Perplexity's; see their [docs](https://pplx.ai/decider-for-mac).

## Tests

With Decider running and the helper installed:

```
./tests/test_helper.sh          # calls the installed helper: real answers, injection, bad bodies, unreachable port
python3 tests/json_escape_check.py   # checks the escaping rules DecideUDF.bas uses (a Python model of them, not VBA)
```

## Licence

MIT. See [LICENSE](LICENSE).
