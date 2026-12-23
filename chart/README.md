# Refresh a PowerPoint chart from Excel

> Update both series in the editable chart from the Quarterly worksheet. Keep slide order and layout. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd chart
python run.py
cd ..
dotnet run --project csharp -- chart
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

Edit Data should show Q4 revenue of 52.5 and a target of 52.

## Expected files

- [from-excel.pptx](expected/from-excel.pptx)
