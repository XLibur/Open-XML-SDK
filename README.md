<!-- omit in toc -->
Open XML SDK
============

> [!NOTE]
>  
> 3.0.0 introduced breaking changes and you should be able to update your package and recompile with limited changes. Please see the [v3.0.0 milestone](https://github.com/OfficeDev/Open-XML-SDK/milestone/1) for issues and PRs that were included.


> [!IMPORTANT]
> This is the XLibur fork of the Open XML SDK. Its packages and assemblies are named `XLibur.DocumentFormat.OpenXml*`, so they can be installed beside Microsoft's `DocumentFormat.OpenXml*`. Namespaces are unchanged, and the assemblies are not strong-named. See the [changelog](CHANGELOG.md).

[![Downloads](https://img.shields.io/nuget/dt/XLibur.DocumentFormat.OpenXml.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml)
[![Build Status](https://office.visualstudio.com/OC/_apis/build/status/OpenXmlSdk/OfficeDev.Open-XML-SDK?branchName=main)](https://office.visualstudio.com/OC/_build/latest?definitionId=7420&branchName=main)
[![Backend Status](https://ointprotocol.visualstudio.com/OInteropTools/_apis/build/status/OpenXML-Schemas?branchName=main)](https://ointprotocol.visualstudio.com/OInteropTools/_build/latest?definitionId=21&branchName=main)

The Open XML SDK is a framework for working with Microsoft Office Word, Excel, and PowerPoint documents. It includes APIs for low-level operations related to OPC packages, Flat OPC files, and Open XML markup in two forms (i.e., strongly-typed classes and LINQ to XML). It is designed to closely follow the Microsoft Office implementation of the ISO 29500 standard, but was not intended to directly provide higher-level abstractions or productivity tools.

These APIs enable scenarios such as:

- High-performance generation of word-processing documents, spreadsheets, and presentations.
- Document modification, such as adding, updating, and removing content and metadata.
- Searching and replacing content using regular expressions.
- Splitting up (shredding) a file into multiple files, and combining multiple files into a single file.
- Updating cached data and embedded spreadsheets for charts in Word/PowerPoint.


Prerequisite for using the Open XML SDK: detailed knowledge of the relevant formats (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-offstandlp) and standards (https://standards.iso.org/ittf/PubliclyAvailableStandards/index.html - search for 29500)


<!-- omit in toc -->
# Table of Contents

- [Packages](#packages)
  - [Framework Support](#framework-support)
- [Known Issues](#known-issues)
- [Documentation](#documentation)
- [If You Have How-To Questions](#if-you-have-how-to-questions)
- [Related tools](#related-tools)

# Packages

The NuGet packages for this fork are on NuGet.org:

| Package | Stable | Prerelease |
|---------|----------|------------|
| XLibur.DocumentFormat.OpenXml.Framework | [![NuGet](https://img.shields.io/nuget/v/XLibur.DocumentFormat.OpenXml.Framework.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml.Framework) | [![NuGet Absolute Latest](https://img.shields.io/nuget/vpre/XLibur.DocumentFormat.OpenXml.Framework.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml.Framework/absoluteLatest) |
| XLibur.DocumentFormat.OpenXml | [![NuGet](https://img.shields.io/nuget/v/XLibur.DocumentFormat.OpenXml.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml) | [![NuGet Absolute Latest](https://img.shields.io/nuget/vpre/XLibur.DocumentFormat.OpenXml.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml/absoluteLatest) |
| XLibur.DocumentFormat.OpenXml.Linq | [![NuGet](https://img.shields.io/nuget/v/XLibur.DocumentFormat.OpenXml.Linq.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml.Linq) | [![NuGet Absolute Latest](https://img.shields.io/nuget/vpre/XLibur.DocumentFormat.OpenXml.Linq.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml.Linq/absoluteLatest) |
| XLibur.DocumentFormat.OpenXml.Features | [![NuGet](https://img.shields.io/nuget/v/XLibur.DocumentFormat.OpenXml.Features.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml.Features) | [![NuGet Absolute Latest](https://img.shields.io/nuget/vpre/XLibur.DocumentFormat.OpenXml.Features.svg)](https://www.nuget.org/packages/XLibur.DocumentFormat.OpenXml.Features/absoluteLatest) |

For latests changes, please see the [changelog](CHANGELOG.md)

# Known Issues

- On .NET Core and .NET 5 and following, ZIP packages do not have a way to stream data. Thus, the working set can explode in certain situations. This is a [known issue](https://github.com/dotnet/runtime/issues/1544).
- On .NET Framework, an `IsolatedStorageException` may be thrown under certain circumstances. This generally occurs when manipulating a large document in an environment with an AppDomain that does not have enough evidence. A sample with a workaround is available [here](/samples/IsolatedStorageExceptionWorkaround).

# Documentation

Please see [Open XML SDK](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk) for the official documentation.

# Performance

We ran tests via XLBench to test our local changes to this library vs the official.

| Test | Official SDK | Fork | Time change | Memory (SDK → fork) |
|:-----|-------------:|-----:|------------:|--------------------:|
| OpenAndReadAll | 1,498 ms | 731 ms | -51% | 633 → 271 MB |
| OpenAndReadAllSheets | 549 ms | 255 ms | -53% | 163 → 76 MB |
| OpenRecalculateAndSave | 4,582 ms | 2,321 ms | -49% | 906 → 455 MB |
| EditAndRecalculate | 25.3 ms | 12.7 ms | -50% | 9.8 → 5.7 MB |
| InsertColumnsAndRecalculate | 32.7 ms | 21.6 ms | -34% | 13.1 → 8.2 MB |
| WriteStyledAndSave | 224 ms | 160 ms | -29% | 136 → 85 MB |
| CreateAndSave | 162 ms | 118 ms | -27% | 134 → 83 MB |
| WriteFormulaInlineAndSave | 229 ms | 173 ms | -25% | 159 → 102 MB |
| FillTemplateAndSave | 21.3 ms | 16.7 ms | -21% | 13.5 → 9.3 MB |
| CreateStockReport | 9.8 ms | 8.3 ms | -16% | 4.9 → 4.2 MB |
| OpenAmendPropertiesAndSave | 0.35 ms | 0.40 ms | +13% | 0.34 → 0.34 MB |


# If you have how-to questions

- [Stack Overflow](http://stackoverflow.com) (tags: **openxml** or **openxml-sdk**)
- How-to samples:
  - [Spreadsheet Samples](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/overview)
  - [Presentation Samples](https://learn.microsoft.com/en-us/office/open-xml/presentation/overview)
  - [Wordprocessing Samples](https://learn.microsoft.com/en-us/office/open-xml/word/overview)
  
# Related tools

- **[Open XML SDK 2.5 Productivity Tool](https://github.com/OfficeDev/Open-XML-SDK/releases/tag/v2.5)**: The Productivity Tool provides viewing and code generation compatible with the Open XML SDK 2.5.
- **[Open XML Powertools](https://github.com/EricWhiteDev/Open-Xml-PowerTools)**: This provides example code and guidance for implementing a wide range of Open XML scenarios.
- **[ClosedXml](https://github.com/closedxml/closedxml)**: This library provides a simplified object model on top of the OpenXml SDK for manipulating and creating Excel documents.
- **[OfficeIMO](https://github.com/EvotecIT/OfficeIMO)**: This library provides a simplified object model on top of the OpenXml SDK for manipulating and creating Word, Excel, PowerPoint documents with support for Markdown, Html and Pdf, and Visio. 
- **[OpenXML-Office](https://github.com/DraviaVemal/OpenXML-Office)**: This nuget library provides a simplified object model on top of the OpenXml SDK manipulating and creating PPT and Excel documents.
- **[Serialize.OpenXml.CodeGen](https://github.com/rmboggs/Serialize.OpenXml.CodeGen)**: This is a tool that converts an OpenXml document into the .NET code required to create it.
- **[Html2OpenXml](https://github.com/onizet/html2openxml)**: This is a tool that takes HTML and converts it to an OpenXml document.
- **[DocxToSource](https://github.com/rmboggs/DocxToSource)**: This is a tool designed to be a replacement for the old OpenXML SDK Productivity Tool.
- **[OOXML Viewer](https://github.com/yuenm18/ooxml-viewer-vscode)**: This is an extension for Visual Studio Code to View and Edit the xml parts of an Office Open XML file and to view a diff with the previous version of an OOXML part when saved from an outside program. Search "OOXML" in the VS Code extensions tab or download it from the [VS Code Marketplace](https://marketplace.visualstudio.com/items?itemName=yuenm18.ooxml-viewer)
- **[ShapeCrawler](https://github.com/ShapeCrawler/ShapeCrawler)**: This library provides a simplified object model on top of the OpenXml SDK to manipulate PowerPoint documents.
- **[OOXML Validator](https://github.com/mikeebowen/ooxml-validator-vscode)**: VS Code extension to validate Office Open XML files.  Search "OOXML" in the VS Code extensions tab or download it from the [VS Code Marketplace](https://marketplace.visualstudio.com/items?itemName=mikeebowen.ooxml-validator-vscode)

# How can I contribute?

We welcome contributions! Many people all over the world have helped make this project better.

- [Contributing](./CONTRIBUTING.md) explains what kinds of contributions we welcome

# Reporting security issues and security bugs

Security issues and bugs should be reported privately, via email, to the Microsoft Security Response Center (MSRC) secure@microsoft.com. You should receive a response within 24 hours. If for some reason you do not, please follow up via email to ensure we received your original message. Further information, including the MSRC PGP key, can be found in the [Security TechCenter](https://www.microsoft.com/en-us/msrc/faqs-report-an-issue?rtc=1).

# .NET Foundation
The Open XML SDK is a [.NET Foundation](https://dotnetfoundation.org/projects) project.

This project has adopted the code of conduct defined by the [Contributor Covenant](https://www.contributor-covenant.org/) to clarify expected behavior in our community. For more information, see the [.NET Foundation Code of Conduct](https://dotnetfoundation.org/about/code-of-conduct).

# License

The Open XML SDK is licensed under the [MIT](./LICENSE) license.
