// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Linq;

namespace DocumentFormat.OpenXml.Benchmarks;

/// <summary>
/// Measures LINQ calls over an element's children: indexed reads into a large shared string table, and the
/// first-child checks that callers make while they append children.
/// </summary>
public class ChildLookupBenchmarks
{
    private const int Lookups = 1_000;
    private const int Appends = 5_000;

    private SharedStringTable _table;
    private int[] _indexes;

    [Params(100_000)]
    public int Strings { get; set; }

    [GlobalSetup]
    public void Setup()
    {
        _table = new SharedStringTable();

        for (var i = 0; i < Strings; i++)
        {
            _table.AppendChild(new SharedStringItem(new Text("s" + i)));
        }

        var random = new Random(42);
        _indexes = Enumerable.Range(0, Lookups).Select(_ => random.Next(Strings)).ToArray();
    }

    [Benchmark]
    public int TableElementAt()
    {
        var sum = 0;

        foreach (var i in _indexes)
        {
            sum += _table.ElementAt(i).GetHashCode() & 1;
        }

        return sum;
    }

    [Benchmark]
    public int ChildElementsElementAt()
    {
        var sum = 0;

        foreach (var i in _indexes)
        {
            sum += _table.ChildElements.ElementAt(i).GetHashCode() & 1;
        }

        return sum;
    }

    [Benchmark]
    public int ElementsElementAt()
    {
        var sum = 0;

        foreach (var i in _indexes)
        {
            sum += _table.Elements().ElementAt(i).GetHashCode() & 1;
        }

        return sum;
    }

    [Benchmark]
    public int AppendCheckingFirstOrDefault()
    {
        var table = new SharedStringTable();
        var found = 0;

        for (var i = 0; i < Appends; i++)
        {
            if (table.ChildElements.FirstOrDefault() is not null)
            {
                found++;
            }

            table.AppendChild(new SharedStringItem());
        }

        return found;
    }

    [Benchmark]
    public int AppendCheckingAny()
    {
        var table = new SharedStringTable();
        var found = 0;

        for (var i = 0; i < Appends; i++)
        {
            if (table.Elements().Any())
            {
                found++;
            }

            table.AppendChild(new SharedStringItem());
        }

        return found;
    }

    [Benchmark]
    public int AppendCheckingTableFirstOrDefault()
    {
        var table = new SharedStringTable();
        var found = 0;

        for (var i = 0; i < Appends; i++)
        {
            if (table.FirstOrDefault() is not null)
            {
                found++;
            }

            table.AppendChild(new SharedStringItem());
        }

        return found;
    }
}
