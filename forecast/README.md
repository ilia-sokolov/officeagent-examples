# Recalculate a pricing forecast

> Change B2 to 15 and the D6 discount to 10%. Calculate the new D8 total and identify any stale caches. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd forecast
python run.py
cd ..
dotnet run --project csharp -- forecast
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

The fresh D8 result is 21,438. Verify the printed calculation source before reading stored values.

## Expected files

- [forecast.xlsx](expected/forecast.xlsx)
