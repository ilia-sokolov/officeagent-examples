# Review changes between clean drafts

> Compare the drafts. Return a tracked redline on the original as Northwind legal. Stop if the comparison is incomplete. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd compare
python run.py
cd ..
dotnet run --project csharp -- compare
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

Verify the company name and term revisions in Word.

## Expected files

- [agreement-redline.docx](expected/agreement-redline.docx)
