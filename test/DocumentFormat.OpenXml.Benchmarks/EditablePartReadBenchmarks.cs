// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.IO;

namespace DocumentFormat.OpenXml.Benchmarks;

/// <summary>
/// Reads a large worksheet from a document opened for editing. On .NET 11, System.IO.Packaging streams the part
/// instead of inflating all of it into memory, so Allocated should drop by about the uncompressed part size
/// compared with .NET 10. The read-only cases are the control: they stream on every runtime. The editable cases
/// also pay for a writable copy of the package and for closing it, on every runtime.
/// </summary>
public class EditablePartReadBenchmarks
{
    private static readonly OpenSettings NoAutoSave = new() { AutoSave = false };

    private byte[] _package = null!;

    [Params(20_000, 50_000)]
    public int Rows { get; set; }

    [GlobalSetup]
    public void Setup()
    {
        _package = LargeWorksheetBenchmarks.CreatePackage(Rows);

        if (CountRows(isEditable: true) != Rows || CountRows(isEditable: false) != Rows)
        {
            throw new InvalidOperationException($"Expected {Rows} rows");
        }

        using var stream = CreateStream(isEditable: false);
        using var document = SpreadsheetDocument.Open(stream, false);
        using var part = LargeWorksheetBenchmarks.GetWorksheetPart(document).GetStream(FileMode.Open, FileAccess.Read);

        Console.WriteLine($"// Worksheet part with {Rows} rows: {part.Length} bytes uncompressed, package {_package.Length} bytes");
    }

    [Benchmark(Baseline = true)]
    public int ReadOnlySaxRead() => CountRows(isEditable: false);

    [Benchmark]
    public int EditableSaxRead() => CountRows(isEditable: true);

    [Benchmark]
    public object ReadOnlyLoadWorksheet() => LoadWorksheet(isEditable: false);

    [Benchmark]
    public object EditableLoadWorksheet() => LoadWorksheet(isEditable: true);

    private int CountRows(bool isEditable)
    {
        using var stream = CreateStream(isEditable);
        using var document = SpreadsheetDocument.Open(stream, isEditable, NoAutoSave);
        using var reader = OpenXmlReader.Create(LargeWorksheetBenchmarks.GetWorksheetPart(document));

        var rows = 0;

        while (reader.Read())
        {
            if (reader.IsStartElement && reader.ElementType == typeof(Row))
            {
                rows++;
            }
        }

        return rows;
    }

    private object LoadWorksheet(bool isEditable)
    {
        using var stream = CreateStream(isEditable);
        using var document = SpreadsheetDocument.Open(stream, isEditable, NoAutoSave);

        return LargeWorksheetBenchmarks.GetWorksheetPart(document).Worksheet;
    }

    private MemoryStream CreateStream(bool isEditable)
    {
        if (!isEditable)
        {
            return new MemoryStream(_package, writable: false);
        }

        var stream = new MemoryStream();
        stream.Write(_package, 0, _package.Length);
        stream.Position = 0;
        return stream;
    }
}
