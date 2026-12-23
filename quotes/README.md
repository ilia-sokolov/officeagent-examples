# Generate two customer quotes

> Generate one quote per quote number. Validate both buyers and their line items before writing anything. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd quotes
python run.py
cd ..
dotnet run --project csharp -- quotes
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

Check that Contoso has two lines and Fabrikam has one.

## Expected files

- [Q-2026-0143.docx](expected/Q-2026-0143.docx)
- [Q-2026-0144.docx](expected/Q-2026-0144.docx)
