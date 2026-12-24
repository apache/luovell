# Apache Luovell (incubating)

Apache Luovell (incubating) is a unified .NET document toolkit for spreadsheets, Word templates, and PDF generation and conversion.

## Incubation disclaimer

Apache Luovell is an effort undergoing incubation at The Apache Software Foundation (ASF), sponsored by the Apache Incubator. Incubation is required of all newly accepted projects until a further review indicates that the infrastructure, communications, and decision-making process have stabilized in a manner consistent with other successful ASF projects. While incubation status is not necessarily a reflection of the completeness or stability of the code, it does indicate that the project has yet to be fully endorsed by the ASF.

## Install

```console
dotnet add package Apache.Luovell --version 0.1.0-incubating
```

`Apache.Luovell` provides module entry points in the `Apache.Luovell` namespace:

```csharp
using Luovell = Apache.Luovell;

Luovell.Excel.SaveAs(path, rows);
Luovell.Word.SaveAsByTemplate(path, templatePath, values);
Luovell.Pdf.ConvertToPdf(inputPath, outputPath);
```

The existing `MiniExcel`, `MiniExcelV2`, `MiniWord`, and `MiniPdf` APIs are also included. Projects migrating from those packages can keep their existing namespaces, classes, and method calls.

The legacy MiniExcel, MiniWord, and MiniPdf APIs are marked with C# obsolete warnings that guide users to the `Excel`, `Word`, and `Pdf` entry points. Their compatibility package IDs depend on `Apache.Luovell` and will continue receiving compatibility releases for the next three Luovell releases.

For project information, visit [github.com/apache/luovell](https://github.com/apache/luovell).
