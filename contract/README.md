# Negotiate a payment clause

> Change thirty days to forty-five days as Legal review and ask about payment approval in a comment. Keep prior markup. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd contract
python run.py
cd ..
dotnet run --project csharp -- contract
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

Check the insertion, deletion and comment in Word with All Markup enabled.

## Expected files

- [reviewed.docx](expected/reviewed.docx)
