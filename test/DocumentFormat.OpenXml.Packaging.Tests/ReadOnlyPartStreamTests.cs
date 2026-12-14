// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Builder;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Framework;
using DocumentFormat.OpenXml.Packaging.Builder;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using Xunit;

namespace DocumentFormat.OpenXml.Packaging.Tests;

/// <summary>
/// System.IO.Packaging 11 streams a part of an editable package only when the part is opened with
/// <see cref="FileAccess.Read"/>, and that stream cannot seek. These tests hold the SDK to both halves.
/// </summary>
public class ReadOnlyPartStreamTests
{
    public static TheoryData<string> ReadOperations => new()
    {
        "RootElement",
        "Reload",
        "OpenXmlReader",
        "Validate",
        "FlatOpc",
        "AddPartFromOtherDocument",
        "ChangeDocumentType",
    };

    [Theory]
    [MemberData(nameof(ReadOperations))]
    public void ReadsOfAnEditablePackageAskForReadAccess(string operation)
    {
        using var stream = CreateWorkbook();
        var requests = new List<PartStreamRequest>();

        using (var document = OpenEditable(stream, requests, forwardOnly: false))
        {
            requests.Clear();
            Run(operation, document);

            var writableReads = requests.Where(r => r.Mode != FileMode.Create && r.Access != FileAccess.Read).ToList();

            Assert.Contains(requests, r => r.Access == FileAccess.Read);
            Assert.Empty(writableReads);
        }
    }

    [Theory]
    [MemberData(nameof(ReadOperations))]
    public void ReadsWorkOnForwardOnlyPartStreams(string operation)
    {
        byte[] workbook;
        using (var source = CreateWorkbook())
        {
            workbook = source.ToArray();
        }

        using var plainStream = new MemoryStream();
        plainStream.Write(workbook, 0, workbook.Length);
        using var forwardOnlyStream = new MemoryStream();
        forwardOnlyStream.Write(workbook, 0, workbook.Length);

        string expected;
        using (var document = SpreadsheetDocument.Open(plainStream, isEditable: true))
        {
            expected = Run(operation, document);
        }

        using (var document = OpenEditable(forwardOnlyStream, new List<PartStreamRequest>(), forwardOnly: true))
        {
            Assert.Equal(expected, Run(operation, document));
        }
    }

    [Fact]
    public void ReloadingAPartWithNoStoredContentAbandonsTheUnsavedRoot()
    {
        using var stream = new MemoryStream();
        using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

        var workbookPart = document.AddWorkbookPart();
        var workbook = new Workbook(new Sheets());
        workbookPart.Workbook = workbook;

        workbook.Reload();

        Assert.False(workbookPart.IsRootElementLoaded);
    }

    [Fact]
    public void ReadingAPartWithNoStoredContentKeepsTheUnsavedRoot()
    {
        using var stream = new MemoryStream();
        using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);

        var workbookPart = document.AddWorkbookPart();
        var workbook = new Workbook(new Sheets());
        workbookPart.Workbook = workbook;

        using (var copy = workbookPart.CopyToMemoryStream())
        {
            Assert.Equal(0, copy.Length);
        }

        Assert.Same(workbook, workbookPart.Workbook);
    }

    private static string Run(string operation, SpreadsheetDocument document)
    {
        var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();

        switch (operation)
        {
            case "RootElement":
                return worksheetPart.Worksheet!.OuterXml;

            case "Reload":
                var worksheet = worksheetPart.Worksheet!;
                worksheet.Reload();
                return worksheet.OuterXml;

            case "OpenXmlReader":
                var names = new StringBuilder();
                using (var reader = OpenXmlReader.Create(worksheetPart))
                {
                    while (reader.Read())
                    {
                        names.Append(reader.LocalName).Append(reader.IsStartElement ? '+' : '-');
                    }
                }

                return names.ToString();

            case "Validate":
                // A part never given a root sends validation through the empty-part check.
                document.WorkbookPart.AddNewPart<SharedStringTablePart>();
                return string.Join("|", new OpenXmlValidator().Validate(document).Select(e => e.Id));

            case "FlatOpc":
                return document.ToFlatOpcString();

            case "AddPartFromOtherDocument":
                using (var target = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook))
                {
                    var copy = target.AddWorkbookPart().AddPart(worksheetPart);
                    return copy.Worksheet!.OuterXml;
                }

            case "ChangeDocumentType":
                document.ChangeDocumentType(SpreadsheetDocumentType.Template);
                return document.WorkbookPart!.Workbook!.OuterXml;

            default:
                throw new ArgumentOutOfRangeException(nameof(operation), operation, null);
        }
    }

    private static SpreadsheetDocument OpenEditable(Stream stream, List<PartStreamRequest> requests, bool forwardOnly)
        => SpreadsheetDocument.CreateDefaultBuilder()
            .Use((package, next) =>
            {
                package.Features.Set<IPackageFeature>(new RecordingPackage(package.Features.GetRequired<IPackageFeature>(), requests, forwardOnly));
                next(package);
            })
            .Build()
            .Open(stream, PackageOpenMode.ReadWrite);

    private static MemoryStream CreateWorkbook()
    {
        var stream = new MemoryStream();

        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();

            var sheetData = new SheetData();
            for (uint row = 1; row <= 50; row++)
            {
                sheetData.AppendChild(new Row(
                    new Cell { CellReference = $"A{row}", CellValue = new CellValue(row.ToString(System.Globalization.CultureInfo.InvariantCulture)), DataType = CellValues.Number },
                    new Cell { CellReference = $"B{row}", CellValue = new CellValue($"text {row}"), DataType = CellValues.String })
                { RowIndex = row });
            }

            worksheetPart.Worksheet = new Worksheet(sheetData);
            workbookPart.Workbook = new Workbook(new Sheets(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = 1,
                Name = "Sheet1",
            }));
        }

        stream.Position = 0;
        return stream;
    }

    private readonly struct PartStreamRequest
    {
        public PartStreamRequest(Uri uri, FileMode mode, FileAccess access)
        {
            Uri = uri;
            Mode = mode;
            Access = access;
        }

        public Uri Uri { get; }

        public FileMode Mode { get; }

        public FileAccess Access { get; }

        public override string ToString() => $"{Uri} {Mode} {Access}";
    }

    private sealed class RecordingPackage : DelegatingPackageFeature
    {
        private readonly List<PartStreamRequest> _requests;
        private readonly bool _forwardOnly;

        public RecordingPackage(IPackageFeature feature, List<PartStreamRequest> requests, bool forwardOnly)
            : base(feature)
        {
            _requests = requests;
            _forwardOnly = forwardOnly;
        }

        public override IPackagePart CreatePart(Uri partUri, string contentType, CompressionOption compressionOption)
            => Wrap(base.CreatePart(partUri, contentType, compressionOption));

        public override IPackagePart GetPart(Uri uriTarget) => Wrap(base.GetPart(uriTarget));

        public override IEnumerable<IPackagePart> GetParts() => base.GetParts().Select(Wrap);

        private IPackagePart Wrap(IPackagePart part) => new RecordingPart(this, part);

        private sealed class RecordingPart : DelegatingPackagePart
        {
            private readonly RecordingPackage _package;

            public RecordingPart(RecordingPackage package, IPackagePart part)
                : base(package, part)
            {
                _package = package;
            }

            public override Stream GetStream(FileMode open, FileAccess write)
            {
                _package._requests.Add(new PartStreamRequest(Uri, open, write));

                var stream = base.GetStream(open, write);

                return _package._forwardOnly && write == FileAccess.Read ? new ForwardOnlyStream(stream) : stream;
            }
        }
    }

    private sealed class ForwardOnlyStream : DelegatingStream
    {
        public ForwardOnlyStream(Stream innerStream)
            : base(innerStream)
        {
        }

        public override bool CanSeek => false;

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }
}
