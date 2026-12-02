// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace DocumentFormat.OpenXml.Features;

/// <summary>
/// A feature that overrides the namespace prefixes used when Open XML elements are written.
/// </summary>
/// <remarks>
/// <para>
/// By default, elements are written with a built-in prefix for their namespace, for example
/// <c>x</c> for SpreadsheetML, so a worksheet is serialized as
/// <c>&lt;x:worksheet xmlns:x="..."&gt;</c>. This is valid, but Office writes the part's own
/// namespace as the default namespace instead, as <c>&lt;worksheet xmlns="..."&gt;</c>.
/// Consumers that parse the XML without a namespace manager can be sensitive to the difference.
/// </para>
/// <para>
/// Register an implementation on <see cref="Packaging.OpenXmlPackage.Features"/> to choose the
/// prefixes instead. When no implementation is registered, the built-in prefixes are used and
/// output is unchanged.
/// </para>
/// <para>
/// The feature applies to every way of writing a part:
/// </para>
/// <list type="bullet">
/// <item><description>
/// Saving a part's root element, through <see cref="OpenXmlPartRootElement.Save()"/>,
/// <see cref="OpenXmlPartRootElement.Save(System.IO.Stream)"/>,
/// <see cref="OpenXmlPartRootElement.WriteTo(System.Xml.XmlWriter)"/> or the save of the package.
/// This covers everything below the root, unknown and extension elements included.
/// </description></item>
/// <item><description>
/// Saving a part through the LINQ to XML extensions, <c>SaveXDocument</c>, <c>SetXDocument</c> and
/// <c>SetXElement</c>. The <c>XDocument</c> itself is not changed.
/// </description></item>
/// <item><description>
/// Writing a part with <see cref="OpenXmlPartWriter"/>. A writer created over a part uses the
/// feature of the part's package. A writer created over a stream has no package, so the feature
/// is passed in <see cref="OpenXmlPartWriterSettings.NamespacePrefixes"/>.
/// </description></item>
/// </list>
/// <para>
/// A part whose root element was never loaded is not written when the package is saved, so it
/// keeps the prefixes it was stored with. Call
/// <see cref="NamespacePrefixFeatureExtensions.RewriteNamespacePrefixes(Packaging.OpenXmlPackage)"/>
/// to rewrite those parts too.
/// </para>
/// <para>
/// The feature does not affect <see cref="OpenXmlElement.Prefix"/>, which continues to report the
/// built-in prefix so that validation XPaths stay well formed. It does not affect an element other
/// than a part root that is written directly through
/// <see cref="OpenXmlElement.WriteTo(System.Xml.XmlWriter)"/>, which writes a fragment and not a
/// part. <see cref="OpenXmlElement.OuterXml"/> on a parsed part root goes through the feature, so
/// it disagrees with a detached clone of the same element. <see cref="OpenXmlElement.InnerXml"/>
/// does not, because it serializes the children directly.
/// </para>
/// <para>
/// A part root whose content was supplied as raw XML and never parsed is written byte for byte
/// when no feature is registered. With a feature, the raw XML is read and copied element by
/// element, which is the only way to reach the element names. It is not parsed into typed
/// elements, so content the SDK does not model is kept. The copy normalizes details such as
/// attribute quotes and the form of an empty element, and the raw XML must be well formed, or an
/// <see cref="System.Xml.XmlException"/> is thrown.
/// </para>
/// <para>
/// <see cref="TryGetPrefix"/> is called once for each namespace in each write of a part, and that
/// answer is used for the whole write.
/// </para>
/// <para>
/// A namespace-qualified attribute needs a prefix, so when the elements around it no longer carry
/// one the writer declares the built-in prefix on each element that has such an attribute. This is
/// invisible in SpreadsheetML, whose attributes are unqualified, but WordprocessingML uses them
/// heavily - <c>w:rsidR</c>, <c>w:val</c>. Calling
/// <see cref="OpenXmlElement.AddNamespaceDeclaration(string, string)"/> on the part root to declare
/// the prefix once keeps those declarations off the individual elements.
/// </para>
/// <para>
/// A namespace declaration already present on an element is preserved even when it binds a prefix
/// to an overridden namespace, so a round-tripped document keeps whatever it declared. This is
/// deliberate: element names come from the override regardless, a qualified attribute still needs a
/// prefix to resolve against, and removing the declaration would strand any <c>mc:Ignorable</c>
/// value naming it.
/// </para>
/// <para>
/// A prefix that is already bound to another namespace is rejected with an
/// <see cref="System.InvalidOperationException"/> naming both namespaces. The prefix can be bound
/// by the built-in table (<c>r</c>, <c>mc</c>, <c>a</c> and the rest), or by the content being
/// written, where a declaration or an element or attribute that uses the prefix binds it anywhere
/// in the part. Taking such a prefix has no good outcome: where the other namespace is declared on
/// the same element the writer refuses it, and where it is declared further out the writer silently
/// rebinds that namespace to a generated prefix, so <c>r:id</c> would ship as <c>p3:id</c> with no
/// error at all. Choose a prefix outside that set, or the empty string for the default namespace.
/// An element written in the default namespace whose own start tag declares a different default
/// namespace is rejected the same way. The returned prefix must also be a valid XML name, or an
/// <see cref="System.Xml.XmlException"/> is thrown.
/// </para>
/// <para>
/// A save checks the whole content before it opens the part for writing, so a rejected prefix
/// leaves the part's previous content in place. This holds for a root element, parsed or not, for
/// the LINQ to XML save, and for <c>RewriteNamespacePrefixes</c>. When the save runs from
/// <see cref="Packaging.OpenXmlPackage.Dispose()"/>, the exception still surfaces there and any
/// parts not yet saved are skipped. <see cref="OpenXmlPartWriter"/> is different, because it
/// empties the part when it is created and cannot know what will be written. It throws from the
/// call that writes the conflicting prefix.
/// </para>
/// </remarks>
/// <example>
/// The following writes SpreadsheetML as the default namespace for a whole package:
/// <code>
/// using var document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
///
/// document.Features.SetNamespacePrefixOverride(
///     OpenXmlNamespacePrefix.DefaultFor("http://schemas.openxmlformats.org/spreadsheetml/2006/main"));
/// </code>
/// </example>
public interface IOpenXmlNamespacePrefixFeature
{
    /// <summary>
    /// Attempts to get the prefix used to write elements that belong to <paramref name="namespaceUri"/>.
    /// </summary>
    /// <param name="namespaceUri">The namespace being written.</param>
    /// <param name="prefix">
    /// When this method returns <see langword="true"/>, the prefix to use.
    /// <see cref="string.Empty"/> writes <paramref name="namespaceUri"/> as the default
    /// (unprefixed) namespace.
    /// </param>
    /// <returns>
    /// <see langword="true"/> if this feature supplies a prefix for <paramref name="namespaceUri"/>;
    /// otherwise <see langword="false"/> to fall back to the built-in prefix.
    /// </returns>
    bool TryGetPrefix(string namespaceUri, out string prefix);
}
