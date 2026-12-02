// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Text;
using System.Xml;

namespace DocumentFormat.OpenXml.Features;

/// <summary>
/// An <see cref="XmlWriter"/> decorator that applies a <see cref="NamespacePrefixOverride"/> to
/// everything written through it. Element prefixes are forced. Attributes and namespace declarations
/// pass through, and the prefixes they bind are reported to the override.
/// </summary>
/// <remarks>
/// <para>
/// The override is applied here rather than while resolving each element's prefix so that it cannot
/// be undone by the writer's own namespace scope. A namespace-qualified attribute forces the
/// underlying writer to declare the built-in prefix on its element - <c>w:rsidR</c> needs a prefix,
/// and an empty one would mean "no namespace" - and from that point
/// <see cref="XmlWriter.LookupPrefix(string)"/> reports that prefix for the namespace. Any decision
/// made from the writer's scope would therefore silently revert to the built-in prefix for the rest
/// of the subtree. Forcing the prefix at the point of writing keeps every element consistent
/// regardless of what is declared around it.
/// </para>
/// <para>
/// Attributes and namespace declarations pass through untouched. An empty prefix on an attribute
/// means "no namespace" rather than "the default namespace", so a qualified attribute must keep a
/// real prefix - and a declaration binding a prefix to an overridden namespace is left in place.
/// Binding both a prefix and the default prefix to one namespace is legal, it does not affect
/// element names once the prefix is forced here, and keeping it is what lets a qualified attribute
/// resolve against the root instead of forcing a fresh declaration onto every element that carries
/// one. Dropping such declarations would also strand any <c>mc:Ignorable</c> or
/// <c>mc:Choice/@Requires</c> value that names the prefix.
/// </para>
/// </remarks>
internal sealed class NamespacePrefixOverrideXmlWriter : ForwardingXmlWriter
{
    private readonly NamespacePrefixOverride _override;

    // The namespace declaration being written, whose value arrives in separate calls.
    private string? _declaredPrefix;
    private StringBuilder? _declaredNamespace;

    public NamespacePrefixOverrideXmlWriter(XmlWriter writer, NamespacePrefixOverride @override)
        : base(writer)
    {
        _override = @override;
    }

    /// <summary>
    /// Gets the namespace resolver of the part being saved.
    /// </summary>
    /// <remarks>
    /// Once an overridden namespace is bound as the default namespace, <see cref="XmlWriter.LookupPrefix(string)"/>
    /// answers with the empty prefix, which <see cref="OpenXmlElement.WriteTo(XmlWriter)"/> treats
    /// as "not found" and resolves through the element's features instead. An element's features
    /// are not cached: each lookup walks to the part root and through the feature chain. Every
    /// element written under the override would pay that walk, so they read the resolver from here.
    /// </remarks>
    internal IOpenXmlNamespaceResolver Resolver => _override.Resolver;

    /// <summary>
    /// Creates a reader for copying XML as it is written: nothing is dropped, and no namespace is
    /// translated the way the reader that loads a typed tree translates them.
    /// </summary>
    internal static XmlReader CreateCopyReader(TextReader xml)
    {
        var settings = OpenXmlElementContext.CreateDefaultXmlReaderSettings();
        settings.ConformanceLevel = ConformanceLevel.Fragment;

        return XmlReader.Create(xml, settings);
    }

    /// <summary>
    /// Writes XML that exists only as text, with the override applied. The copy is lexical: the
    /// typed parser is not involved, so content the SDK cannot model is carried through.
    /// </summary>
    /// <exception cref="XmlException">The text is not well-formed XML.</exception>
    public void WriteRawXml(string outerXml)
    {
        using var reader = CreateCopyReader(new StringReader(outerXml));

        reader.Read();

        if (reader.NodeType == XmlNodeType.XmlDeclaration)
        {
            reader.Read();
        }

        // XmlWriter.WriteNode calls back into the members of this writer, which is what applies the override.
        while (!reader.EOF)
        {
            WriteNode(reader, defattr: false);
        }
    }

    public override void WriteStartElement(string? prefix, string localName, string? ns)
        => Inner.WriteStartElement(_override.ElementPrefix(prefix, ns), localName, ns);

    public override void WriteStartAttribute(string? prefix, string localName, string? ns)
    {
        _declaredPrefix = NamespacePrefixOverride.DeclaredPrefix(prefix, localName);

        if (_declaredPrefix is null)
        {
            _override.Observe(prefix, ns);
        }
        else
        {
            _declaredNamespace?.Clear();
        }

        Inner.WriteStartAttribute(prefix, localName, ns);
    }

    public override void WriteString(string? text)
    {
        if (_declaredPrefix is not null)
        {
            (_declaredNamespace ??= new StringBuilder()).Append(text);
        }

        Inner.WriteString(text);
    }

    public override void WriteEndAttribute()
    {
        // Reported before the inner writer ends the attribute, so that a conflict is described by
        // this feature's message rather than by the writer's.
        if (_declaredPrefix is { } declaredPrefix)
        {
            _declaredPrefix = null;
            _override.ObserveDeclaration(declaredPrefix, _declaredNamespace?.ToString() ?? string.Empty);
        }

        Inner.WriteEndAttribute();
    }

    /// <summary>
    /// Does nothing. The wrapped writer is owned by the caller and outlives this decorator.
    /// </summary>
    public override void Close()
    {
    }
}
