// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Spreadsheet;

namespace DocumentFormat.OpenXml.Benchmarks;

/// <summary>
/// Measures <see cref="OpenXmlPartWriter.WriteStartElement(OpenXmlElement)"/>, the SAX export pattern of writing a start
/// tag from an element that carries its own attributes.
/// </summary>
public class SaxWriterBenchmarks
{
    private const int Rows = 10_000;
    private const int Columns = 10;

    private Row _row;
    private Cell _cell;
    private CellValue _value;

    [GlobalSetup]
    public void Setup()
    {
        _row = new Row { RowIndex = 1, Spans = new ListValue<StringValue> { InnerText = "1:10" } };
        _cell = new Cell { CellReference = "A1", StyleIndex = 3, DataType = CellValues.SharedString };
        _value = new CellValue("0");
    }

    /// <summary>
    /// Writes the same elements over and over, so only the writer's own cost is measured.
    /// </summary>
    [Benchmark]
    public long WriteReusedElements()
    {
        using var stream = new NonwritingStream();

        using (var writer = new OpenXmlPartWriter(stream))
        {
            writer.WriteStartElement(new SheetData());

            for (var r = 0; r < Rows; r++)
            {
                writer.WriteStartElement(_row);

                for (var c = 0; c < Columns; c++)
                {
                    writer.WriteStartElement(_cell);
                    writer.WriteElement(_value);
                    writer.WriteEndElement();
                }

                writer.WriteEndElement();
            }

            writer.WriteEndElement();
        }

        return stream.Length;
    }

    /// <summary>
    /// Creates a new row and cell for each start tag, as an export loop does.
    /// </summary>
    [Benchmark]
    public long WriteNewElements()
    {
        using var stream = new NonwritingStream();

        using (var writer = new OpenXmlPartWriter(stream))
        {
            writer.WriteStartElement(new SheetData());

            for (uint r = 1; r <= Rows; r++)
            {
                writer.WriteStartElement(new Row { RowIndex = r });

                for (var c = 0; c < Columns; c++)
                {
                    writer.WriteStartElement(new Cell { CellReference = "A1", StyleIndex = 3U, DataType = CellValues.SharedString });
                    writer.WriteElement(_value);
                    writer.WriteEndElement();
                }

                writer.WriteEndElement();
            }

            writer.WriteEndElement();
        }

        return stream.Length;
    }
}
