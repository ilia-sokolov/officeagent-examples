# OfficeAgent examples

Make a change to an existing Office file and check it in Word, Excel or PowerPoint. Each folder includes synthetic inputs, an agent prompt, a Python script and sample output. The [C# runner](csharp/Program.cs) uses the same inputs.

| Task | What to check |
| --- | --- |
| [Negotiate a payment clause](contract/) | Check the insertion, deletion and comment in Word with All Markup enabled. |
| [Generate two customer quotes](quotes/) | Check that Contoso has two lines and Fabrikam has one. |
| [Recalculate a pricing forecast](forecast/) | The fresh D8 result is 21,438. Verify the printed calculation source before reading stored values. |
| [Prepare a monthly management report](monthly/) | Check the March heading and the three monthly categories in the editable chart. |
| [Refresh a PowerPoint chart from Excel](chart/) | Edit Data should show Q4 revenue of 52.5 and a target of 52. |
| [Fill a corporate slide template](template/) | Compare the title slide, logo and layout with the original. |
| [Review changes between clean drafts](compare/) | Verify the company name and term revisions in Word. |

Run each folder once from a fresh checkout. After all seven examples have run in both languages, `python verify.py` checks the sample outputs and both sets of local files.

## Python

Use Python 3.12 in a fresh virtual environment. From the repository root run

```sh
python -m pip install -r requirements.txt
cd contract
python run.py
```

Open `out/reviewed.docx` in Word and turn on All Markup. Compare the content with [the example output](contract/expected/reviewed.docx). File hashes can differ because revision timestamps and document identifiers vary.

## C#

With the .NET 10 SDK, run the following from the repository root. Replace `contract` with any example folder name.

```sh
dotnet run --project csharp -- contract
```

The C# forecast uses the OfficeAgent formula evaluator. The Python example also works with the released 0.1.1 client. It evaluates this trusted sample in memory with the separate formulas package when native calculation is unavailable. The stored total in that case can still be stale. Review external references before evaluating any other workbook.

[Python documentation](https://ilia-sokolov.github.io/officeagent-python/) · [C# and agent setup](https://ilia-sokolov.github.io/OfficeAgent.NET/) · [Claude Code and Codex](https://ilia-sokolov.github.io/officeagent-python/skills/)
