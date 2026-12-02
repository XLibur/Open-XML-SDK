// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
#if FEATURE_ASYNC_SAX_XML
using System.Threading.Tasks;
#endif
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
    private readonly bool _ownsInner;

    // A namespace declaration is held back until its value, the namespace, has arrived, and is
    // sent on only once the override has accepted it. A rejected declaration then leaves the inner
    // writer between two attributes, where it can still be closed, rather than inside one.
    private string? _declaredPrefix;
    private string? _declaredNamespace;
    private string? _xmlnsAttributeNamespace;

    /// <param name="writer">The writer to decorate.</param>
    /// <param name="override">The override of the write that <paramref name="writer"/> serves.</param>
    /// <param name="ownsInner">
    /// <see langword="true"/> when this decorator is the only handle to <paramref name="writer"/>,
    /// so that closing it closes the writer. Otherwise the caller owns the writer, which outlives
    /// this decorator.
    /// </param>
    public NamespacePrefixOverrideXmlWriter(XmlWriter writer, NamespacePrefixOverride @override, bool ownsInner = false)
        : base(writer)
    {
        _override = @override;
        _ownsInner = ownsInner;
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
        => XmlReader.Create(xml, OpenXmlElementContext.CreateDefaultXmlReaderSettings());

    /// <inheritdoc cref="CreateCopyReader(TextReader)"/>
    internal static XmlReader CreateCopyReader(Stream xml)
        => XmlReader.Create(xml, OpenXmlElementContext.CreateDefaultXmlReaderSettings());

    /// <summary>
    /// Writes XML that exists only as text, with the override applied. The copy is lexical: the
    /// typed parser is not involved, so content the SDK cannot model is carried through.
    /// </summary>
    /// <exception cref="XmlException">The text is not well-formed XML.</exception>
    public void WriteRawXml(string outerXml)
    {
        using var reader = CreateCopyReader(new StringReader(outerXml));

        Copy(reader, writeDeclaration: false);
    }

    /// <summary>
    /// Writes a whole document from <paramref name="reader"/>, its XML declaration included, with
    /// the override applied. The copy is lexical, as for <see cref="WriteRawXml"/>.
    /// </summary>
    /// <exception cref="XmlException">The document is not well-formed XML.</exception>
    public void WriteDocument(XmlReader reader) => Copy(reader, writeDeclaration: true);

    private void Copy(XmlReader reader, bool writeDeclaration)
    {
        reader.Read();

        if (reader.NodeType == XmlNodeType.XmlDeclaration)
        {
            if (writeDeclaration)
            {
                if (reader.GetAttribute("standalone") is { } standalone)
                {
                    WriteStartDocument(standalone == "yes");
                }
                else
                {
                    WriteStartDocument();
                }
            }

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
            Inner.WriteStartAttribute(prefix, localName, ns);
        }
        else
        {
            _xmlnsAttributeNamespace = ns;
            _declaredNamespace = null;
        }
    }

    public override void WriteString(string? text)
    {
        if (_declaredPrefix is null)
        {
            Inner.WriteString(text);
        }
        else
        {
            _declaredNamespace += text;
        }
    }

    public override void WriteEndAttribute()
    {
        if (_declaredPrefix is not { } declaredPrefix)
        {
            Inner.WriteEndAttribute();
            return;
        }

        var declaredNamespace = _declaredNamespace ?? string.Empty;

        _declaredPrefix = null;
        _override.ObserveDeclaration(declaredPrefix, declaredNamespace);

        if (declaredPrefix.Length == 0)
        {
            Inner.WriteStartAttribute(string.Empty, OpenXmlElementContext.XmlnsPrefix, _xmlnsAttributeNamespace);
        }
        else
        {
            Inner.WriteStartAttribute(OpenXmlElementContext.XmlnsPrefix, declaredPrefix, _xmlnsAttributeNamespace);
        }

        Inner.WriteString(declaredNamespace);
        Inner.WriteEndAttribute();
    }

    public override void Close()
    {
        if (_ownsInner)
        {
            Inner.Close();
        }
    }

#if FEATURE_ASYNC_SAX_XML
    public override Task WriteStartElementAsync(string? prefix, string localName, string? ns)
        => Inner.WriteStartElementAsync(_override.ElementPrefix(prefix, ns), localName, ns);

    protected override Task WriteAttributeAsync(string? prefix, string localName, string? ns, string value)
    {
        if (NamespacePrefixOverride.DeclaredPrefix(prefix, localName) is { } declaredPrefix)
        {
            _override.ObserveDeclaration(declaredPrefix, value);
        }
        else
        {
            _override.Observe(prefix, ns);
        }

        return base.WriteAttributeAsync(prefix, localName, ns, value);
    }
#endif
}
