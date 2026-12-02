// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Packaging;
using System;
using System.IO;
using System.Text;
using System.Xml;

namespace DocumentFormat.OpenXml.Features;

/// <summary>
/// Extension methods for registering an <see cref="IOpenXmlNamespacePrefixFeature"/>.
/// </summary>
public static class NamespacePrefixFeatureExtensions
{
    /// <summary>
    /// Registers a feature that controls the namespace prefixes used when elements are written.
    /// </summary>
    /// <param name="features">
    /// The feature collection to register on. This must be a writable collection such as
    /// <see cref="Packaging.OpenXmlPackage.Features"/>; an element's feature collection is read-only.
    /// </param>
    /// <param name="feature">The feature to register.</param>
    /// <exception cref="ArgumentNullException"><paramref name="features"/> or <paramref name="feature"/> is <see langword="null"/>.</exception>
    public static void SetNamespacePrefixOverride(this IFeatureCollection features, IOpenXmlNamespacePrefixFeature feature)
    {
        if (features is null)
        {
            throw new ArgumentNullException(nameof(features));
        }

        if (feature is null)
        {
            throw new ArgumentNullException(nameof(feature));
        }

        features.Set(feature);
    }

    /// <summary>
    /// Registers a callback that controls the namespace prefixes used when elements are written.
    /// </summary>
    /// <param name="features">The feature collection, usually a package's.</param>
    /// <param name="resolver">
    /// Returns the prefix for a namespace, <see cref="string.Empty"/> to write it as the default
    /// namespace, or <see langword="null"/> to use the built-in prefix.
    /// </param>
    /// <exception cref="ArgumentNullException"><paramref name="features"/> or <paramref name="resolver"/> is <see langword="null"/>.</exception>
    public static void SetNamespacePrefixOverride(this IFeatureCollection features, Func<string, string?> resolver)
    {
        // Checked before building the feature so a null collection is reported as such, rather than
        // surfacing as a complaint about the resolver.
        if (features is null)
        {
            throw new ArgumentNullException(nameof(features));
        }

        features.SetNamespacePrefixOverride(OpenXmlNamespacePrefix.Create(resolver));
    }

    /// <summary>
    /// Rewrites the parts of <paramref name="package"/> that have not been loaded, so that they use
    /// the prefixes of the registered <see cref="IOpenXmlNamespacePrefixFeature"/> too.
    /// </summary>
    /// <param name="package">The package to rewrite. It must be open for writing.</param>
    /// <remarks>
    /// <para>
    /// A part whose root element was never loaded is not written when the package is saved, so it
    /// keeps the prefixes it was stored with. This method closes that gap on request. It does
    /// nothing when no feature is registered.
    /// </para>
    /// <para>
    /// Only parts that hold Open XML markup are considered, which are those with a content type of
    /// the form <c>application/vnd.*+xml</c>. Custom XML parts, images and other embedded content are
    /// left alone. A part whose root element is loaded is skipped, because saving that root applies
    /// the feature. A part in which no element would get a different prefix is not written, so its
    /// stored bytes are untouched and calling this method again changes nothing.
    /// </para>
    /// <para>
    /// The XML is copied as it is read and is not parsed into typed elements, so content the SDK
    /// does not model is kept. The copy is not byte for byte: a rewritten part is encoded as UTF-8,
    /// details such as attribute quotes and the form of an empty element are normalized, and line
    /// breaks outside text are written as a line feed.
    /// </para>
    /// <para>
    /// Each part is rewritten on its own. When a part is rejected, that part and the parts after it
    /// keep their stored content, and the parts before it stay rewritten.
    /// </para>
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="package"/> is <see langword="null"/>.</exception>
    /// <exception cref="InvalidOperationException">A prefix the feature supplies is bound to another namespace in a part.</exception>
    /// <exception cref="XmlException">A part is not well-formed XML, or a prefix the feature supplies is not a valid XML name.</exception>
    public static void RewriteNamespacePrefixes(this OpenXmlPackage package)
    {
        if (package is null)
        {
            throw new ArgumentNullException(nameof(package));
        }

        foreach (var part in package.GetAllParts())
        {
            if (!part.IsRootElementLoaded
                && IsOpenXmlMarkup(part)
                && NamespacePrefixOverride.TryCreate(part.Features) is { } prefixOverride)
            {
                RewriteStoredXml(part, prefixOverride);
            }
        }
    }

    // A custom XML part takes whatever content type its package gives it, so it is excluded by relationship.
    private const string CustomXmlRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";

    private static bool IsOpenXmlMarkup(OpenXmlPart part)
        => part.ContentType.StartsWith("application/vnd.", StringComparison.OrdinalIgnoreCase)
        && part.ContentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)
        && !string.Equals(part.RelationshipType, CustomXmlRelationshipType, StringComparison.Ordinal);

    private static void RewriteStoredXml(OpenXmlPart part, NamespacePrefixOverride prefixOverride)
    {
        // Checked on the stored stream itself, so the size limit applies before anything is buffered.
        using (var source = part.GetStream(FileMode.Open, FileAccess.Read))
        {
            if (source.Length == 0)
            {
                return;
            }

            using var reader = NamespacePrefixOverrideXmlWriter.CreateCopyReader(source, part.MaxCharactersInPart);

            if (!prefixOverride.ObserveAll(reader))
            {
                return;
            }
        }

        // The part is read from and written to the same storage, so its stored form is copied first.
        using var stored = new MemoryStream();

        using (var source = part.GetStream(FileMode.Open, FileAccess.Read))
        {
            source.CopyTo(stored);
        }

        stored.Position = 0;

        using var target = part.GetStream(FileMode.Create, FileAccess.Write);
        using var xmlWriter = new XmlDOMTextWriter(target, new XmlWriterSettings { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize });
        using var overrideWriter = new NamespacePrefixOverrideXmlWriter(xmlWriter, prefixOverride);
        using var copy = NamespacePrefixOverrideXmlWriter.CreateCopyReader(stored, part.MaxCharactersInPart);

        overrideWriter.WriteDocument(copy);
    }
}
