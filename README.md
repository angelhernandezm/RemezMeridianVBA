# Remez for Excel

A Bible study companion in one 64-bit Excel workbook. You ask questions in a dialog, [Meridian](https://github.com/angelhernandezm/meridian) carries them to the AI model through its COM interface, and the model calls functions in the workbook to look up the verses.

![The Remez dialog](docs/dialog.png)

*This picture was drawn outside Excel from the workbook's own layout code. The answer in it is sample text.*

## What it does

| Tab | What you get | Needs Meridian |
|---|---|---|
| Ask | Answers in English, Spanish or Hebrew, with the verses quoted in boxes | Yes |
| Compare | One passage in every version, or two events side by side | No |
| Patterns | Where a word appears and which words keep it company | No |
| Numbers | Verses that state a number, its traditional meaning, and gematria | No |
| Cross-references | Passages that readers link to this one | No |
| History | Everything you asked, also kept on the History sheet | No |

There are worksheet functions too: `=VERSE("John 3:16")`, `=GEMATRIAOF(A1)` and `=VERSESWITH("covenant")`.

## Set it up

You need Windows, 64-bit Excel, the [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0) and an [Anthropic API key](https://platform.claude.com/).

1. Get the files:
   ```powershell
   git clone https://github.com/angelhernandezm/RemezMeridianVBA.git
   cd RemezMeridianVBA
   ```
   If you download the workbook in a browser instead, right-click it, choose **Properties**, tick **Unblock** and press **OK**. Excel blocks macros in downloaded files.
2. Close Excel, then set up Meridian:
   ```powershell
   powershell -ExecutionPolicy Bypass -File setup\Install-MeridianCom.ps1
   ```
   It builds the COM server of Meridian 1.1.0, registers it (Windows asks for approval once) and asks for your API key.
3. Open `Remez.xlsm` and choose **Enable Content**. The dialog opens by itself. If you close it, press **Open Remez**.

You can skip step 2 to try everything except Ask.

The API key is saved as an environment variable of your Windows account. It is never in the workbook. To replace it, run the script again with `-NewKey`. To use another model, add for example `-Model claude-sonnet-5-6`, which costs less.

If you set up an earlier version of this workbook, run the script again: Remez now needs Meridian 1.1.0. Your key and model stay as they are.

To remove Meridian's COM server, run this as administrator, then delete the folder:

```powershell
regsvr32 /u "C:\Program Files\Meridian\com-x64\Meridian.Interop.Com.comhost.dll"
```

### Setting up Meridian by hand

Use this instead of step 2 if you already work with Meridian's source and want to keep a single copy of its files.

1. Close every Excel window, or Windows can't replace the files that Excel has loaded. Then open PowerShell **as administrator** in your Meridian folder, on version 1.1.0 or later, and run:
   ```powershell
   Remove-Item src\Meridian.Interop.Com\bin, src\Meridian.Interop.Com\obj -Recurse -Force -ErrorAction SilentlyContinue
   dotnet publish src\Meridian.Interop.Com -r win-x64 --self-contained false -c Release
   regsvr32 src\Meridian.Interop.Com\bin\Release\net10.0\win-x64\publish\Meridian.Interop.Com.comhost.dll
   ```
2. Press Start, search for **Edit environment variables for your account**, and add:

   | Name | Value |
   |---|---|
   | `MERIDIAN_DEFAULT_PROVIDER` | `Anthropic` |
   | `MERIDIAN_ANTHROPIC_API_KEY` | your key |
   | `MERIDIAN_ANTHROPIC_CHAT_MODEL` | `claude-opus-5-6` |
   | `MERIDIAN_TIMEOUT_SECONDS` | `300` |

3. Open Excel again. It only reads these when it starts.

## If something goes wrong

- **Nothing opens, or macros are blocked:** unblock the file (step 1), then choose Enable Content.
- **Ask says Meridian isn't ready:** close every Excel window and open the workbook again. If that doesn't help, run the setup script again. Its last step checks that Meridian starts.
- **"Method not found":** the folder that Excel loads mixes files of two Meridian builds, usually because Excel was open during `dotnet publish`. Close Excel, make sure no `EXCEL.EXE` is left in Task Manager, and set up Meridian again.
- **`regsvr32` fails with 0x80070005:** that means access denied. Run it from a PowerShell window opened as administrator.
- **To check everything at once:** press Alt+F11, then Ctrl+G, type `? SelfTest()` and press Enter.
- **An answer takes too long:** press **Stop**. It ends the question right away, unless a lookup is running, which finishes first.

## How it stays honest

- The AI never writes the verses. It names a reference, and the workbook fills the box from its stored text.
- Counts, gematria and word patterns are calculated in code.
- Answers keep what the text says, how tradition reads it, and the AI's opinion apart.
- Explanations can still be wrong. Your question and the verses that were looked up are sent to Anthropic.

## How it uses Meridian

The workbook uses `Meridian.AgentService`. All of it is in `src/RemezMeridian.bas`:

- **Tools:** `RegisterTool` describes the workbook's eight lookups to the model (`src/tools.json`), and `RegisterAgent` gives it its instructions (`src/prompt.txt`). When the model asks for a lookup, `WaitForRun` returns `tool`, Excel runs the VBA function, and `SubmitToolResult` sends back the result.
- **Staying responsive:** `StartRun` works in the background, and Excel asks how it is going ten times a second. **Stop** calls `CancelRun`.
- **Conversations:** a chat is one Meridian session, so a follow-up question still has the earlier lookups. Meridian caches the repeated part, which costs less.
- **Cut-off answers:** `GetFinishReason` tells when an answer reached the length limit or was declined, and Remez says so.

A question can use up to 30 lookups. After that, the model has to answer with what it has.

## The texts

The workbook holds the King James Version, the Open Ethiopian Bible in English, the Hebrew Bible (Westminster Leningrad Codex) and the OpenBible.info cross-references (CC BY). The About sheet has the sources and what to know about each.

The NIV, the Complete Jewish Bible and the Reina Valera are under copyright, so they aren't included.

## What has been tested

- The lookups were run in LibreOffice and compared with the [Python Remez](https://github.com/angelhernandezm/Remez): 97 of 97 results were the same.
- The Ask code was run in LibreOffice against Meridian 1.1.0's own agent class, with a stand-in for the AI service: all eight lookups, follow-up questions, stopping, cut-off and declined answers, and errors.
- The dialog's code was run with stand-in controls. Its stored form has the same bytes as an empty one saved by Excel, except for its size, name and title.
- Meridian tests its COM registration and classes on Windows, from a script.
- The workbook was tried in 64-bit Excel on Windows, with Meridian 1.1.0 set up by hand.
- **Not tested yet:** the setup script on Windows.

## Change it

The VBA is in `src/` as text. After a change, put it into the workbook:

```
pip install flask anthropic xlsxwriter
python tools/build_workbook.py
```

Add `--remez ../Remez` to rebuild the data from a checkout of the Python Remez as well. This starts a new workbook with an empty History sheet.

After a change to `src/prompt.txt`, `src/tools.json` or `src/about.txt`, use `--remez` too.

To run the tests (they need LibreOffice with its Python bridge, and the second one a checkout of Meridian and the .NET 10 SDK):

```
python tests/compare_with_python.py --remez ../Remez
python tests/ask_through_meridian.py --meridian ../meridian
```

## License

Remez for Excel is under the [MIT License](LICENSE). The texts and cross-references keep their own terms, which the About sheet lists.
