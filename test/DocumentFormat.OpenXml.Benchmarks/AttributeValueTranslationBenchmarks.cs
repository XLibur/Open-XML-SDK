// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Features;

namespace DocumentFormat.OpenXml.Benchmarks;

/// <summary>
/// Measures the namespace translation that parsing applies to every attribute value, for the values a worksheet holds.
/// </summary>
public class AttributeValueTranslationBenchmarks
{
    private static readonly string[] Values = ["A1", "J50000", "s", "3", "1:10", "rId1", "x14ac"];

    private readonly OpenXmlNamespaceResolver _resolver = new();

    [Benchmark(OperationsPerInvoke = 7)]
    public int TranslateCellValues()
    {
        var found = 0;

        foreach (var value in Values)
        {
            if (_resolver.TryGetExtendedNamespace(value, out _))
            {
                found++;
            }
        }

        return found;
    }
}
