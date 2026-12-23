# Prepare a monthly management report

> Prepare a March management deck. Show January to March revenue of 41, 44.5 and 47 against targets of 40, 45 and 50. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd monthly
python run.py
cd ..
dotnet run --project csharp -- monthly
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

Check the March heading and the three monthly categories in the editable chart.

## Expected files

- [monthly.pptx](expected/monthly.pptx)
