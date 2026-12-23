# Fill a corporate slide template

> Set the title to Annual client review and the subtitle to Contoso Ltd. Keep the original theme. Preview the change first. Write new files only under out.

Run from the repository root with the [prerequisites](../README.md).

```sh
cd template
python run.py
cd ..
dotnet run --project csharp -- template
```

Python writes to `out/` and C# to `out/csharp/` under this folder. Use a fresh checkout for a repeat run.

Compare the title slide, logo and layout with the original.

## Expected files

- [client.pptx](expected/client.pptx)
