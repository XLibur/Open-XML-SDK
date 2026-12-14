// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Benchmarks;

[MemoryDiagnoser]
public class InnerTextBenchmarks
{
    private Body _body = null!;
    private Paragraph _paragraph = null!;
    private Run _run = null!;

    [GlobalSetup]
    public void Setup()
    {
        _body = new Body();

        for (var p = 0; p < 200; p++)
        {
            var paragraph = new Paragraph();

            for (var r = 0; r < 3; r++)
            {
                paragraph.AppendChild(new Run(new Text($"paragraph {p} run {r} ")));
            }

            _body.AppendChild(paragraph);
        }

        _paragraph = (Paragraph)_body.FirstChild!;
        _run = (Run)_paragraph.FirstChild!;
    }

    [Benchmark]
    public string Body() => _body.InnerText;

    [Benchmark]
    public string Paragraph() => _paragraph.InnerText;

    [Benchmark]
    public string Run() => _run.InnerText;
}
