// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Framework;
using DocumentFormat.OpenXml.Framework.Metadata;
using DocumentFormat.OpenXml.Spreadsheet;

namespace DocumentFormat.OpenXml.Benchmarks;

/// <summary>
/// Measures <see cref="ElementFactoryCollection.Create"/>, which runs once for every child element parsed.
/// </summary>
public class ElementFactoryBenchmarks
{
    private ElementFactoryCollection _rowChildren;
    private ElementFactoryCollection _cellChildren;
    private ElementFactoryCollection _worksheetChildren;
    private OpenXmlQualifiedName _cell;
    private OpenXmlQualifiedName _cellValue;
    private OpenXmlQualifiedName _sheetData;
    private OpenXmlQualifiedName _unknown;

    [GlobalSetup]
    public void Setup()
    {
        _rowChildren = new Row().Metadata.Children;
        _cellChildren = new Cell().Metadata.Children;
        _worksheetChildren = new Worksheet().Metadata.Children;

        // The reader hands back strings from its own NameTable, not the metadata's literals, so copy them to
        // keep the reference-equality shortcut in string comparison out of the measurement.
        _cell = Copy(new Cell().QName);
        _cellValue = Copy(new CellValue().QName);
        _sheetData = Copy(new SheetData().QName);
        _unknown = new OpenXmlQualifiedName(Copy(new Cell().QName).Namespace, "zzz");
    }

    [Benchmark]
    public OpenXmlElement CellInRow() => _rowChildren.Create(_cell);

    [Benchmark]
    public OpenXmlElement CellValueInCell() => _cellChildren.Create(_cellValue);

    [Benchmark]
    public OpenXmlElement SheetDataInWorksheet() => _worksheetChildren.Create(_sheetData);

    [Benchmark]
    public OpenXmlElement UnknownInWorksheet() => _worksheetChildren.Create(_unknown);

    private static OpenXmlQualifiedName Copy(OpenXmlQualifiedName qname)
        => new(new OpenXmlNamespace(new string(qname.Namespace.Uri.ToCharArray())), new string(qname.Name.ToCharArray()));
}
