// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Xml;

namespace DocumentFormat.OpenXml.Features;

/// <summary>
/// The prefix decisions for one write. Asks the registered <see cref="IOpenXmlNamespacePrefixFeature"/>
/// once per namespace, and rejects a prefix it supplies when the same write binds that prefix to
/// another namespace.
/// </summary>
/// <remarks>
/// <para>
/// Taking a prefix that is bound to another namespace has no good outcome. Where the other
/// namespace is declared on the same element the writer rejects it outright ("the prefix cannot be
/// redefined"); where it is declared further out the writer silently rebinds that namespace to a
/// generated prefix, so <c>r:id</c> ships as <c>p3:id</c> with no error at all. Callers cannot be
/// expected to know which prefixes a loaded document uses, so this is reported here rather than
/// left to the writer.
/// </para>
/// <para>
/// The rules are applied to the bindings reported to this instance, in any order. A writer reports
/// them as it writes. A save that would truncate its target first reports the same bindings from
/// the content it is about to write, so that a rejected prefix leaves the target untouched.
/// </para>
/// <para>Not thread safe. One instance serves one write.</para>
/// </remarks>
internal sealed class NamespacePrefixOverride
{
    private const string XmlnsNamespace = "http://www.w3.org/2000/xmlns/";
    private const string XmlNamespace = "http://www.w3.org/XML/1998/namespace";

    private readonly IOpenXmlNamespacePrefixFeature _feature;

    // A null value: the feature does not claim the namespace.
    private readonly Dictionary<string, string?> _answers = new(StringComparer.Ordinal);

    private readonly Dictionary<string, Binding> _bindings = new(StringComparer.Ordinal);

    // Consecutive elements almost always share one namespace string instance, and consecutive
    // qualified attributes one prefix and namespace, so a reference check skips the hashing.
    private string? _lastNamespace;
    private string? _lastAnswer;
    private string? _lastObservedPrefix;
    private string? _lastObservedNamespace;

    private string? _openStartTagDefaultNamespace;

    private NamespacePrefixOverride(IOpenXmlNamespacePrefixFeature feature, IOpenXmlNamespaceResolver resolver)
    {
        _feature = feature;
        Resolver = resolver;
    }

    /// <summary>
    /// Gets the built-in prefix table of the content being written.
    /// </summary>
    public IOpenXmlNamespaceResolver Resolver { get; }

    /// <summary>
    /// Creates the override for a write from <paramref name="features"/>, or returns
    /// <see langword="null"/> when no <see cref="IOpenXmlNamespacePrefixFeature"/> is registered.
    /// </summary>
    public static NamespacePrefixOverride? TryCreate(IFeatureCollection features)
        => features.Get<IOpenXmlNamespacePrefixFeature>() is { } feature ? new(feature, features.GetNamespaceResolver()) : null;

    public static NamespacePrefixOverride Create(IOpenXmlNamespacePrefixFeature feature, IOpenXmlNamespaceResolver resolver)
        => new(feature, resolver);

    /// <summary>
    /// Gets the prefix to write an element with: the feature's prefix for <paramref name="ns"/>, or
    /// <paramref name="written"/> when the feature does not claim the namespace.
    /// </summary>
    /// <param name="written">
    /// The prefix the element would be written with. May be <see langword="null"/> when it is not
    /// known yet, in which case it comes from a declaration or the built-in table.
    /// </param>
    /// <param name="ns">The namespace of the element.</param>
    /// <exception cref="InvalidOperationException">The feature's prefix is bound to another namespace.</exception>
    /// <exception cref="XmlException">The feature's prefix is not a valid XML name.</exception>
    public string? ElementPrefix(string? written, string? ns)
    {
        _openStartTagDefaultNamespace = null;

        // A prefix cannot be bound to the empty namespace, so the feature is not asked about it.
        if (string.IsNullOrEmpty(ns))
        {
            return written;
        }

        // XML Namespaces 1.0 binds the XML namespace to the xml prefix only, so it is not asked about either.
        if (string.Equals(ns, XmlNamespace, StringComparison.Ordinal))
        {
            Observe(written, ns);
            return written;
        }

        if (!ReferenceEquals(ns, _lastNamespace))
        {
            _lastAnswer = Answer(ns!);
            _lastNamespace = ns;
        }

        if (_lastAnswer is null)
        {
            Observe(written, ns);
            return written;
        }

        if (_lastAnswer.Length == 0)
        {
            _openStartTagDefaultNamespace = ns;
        }

        return _lastAnswer;
    }

    /// <summary>
    /// Gets the prefix an attribute declares when its name makes it a namespace declaration, with
    /// the empty string for the default namespace. Returns <see langword="null"/> for any other attribute.
    /// </summary>
    public static string? DeclaredPrefix(string? prefix, string localName)
    {
        if (string.IsNullOrEmpty(prefix))
        {
            return localName == OpenXmlElementContext.XmlnsPrefix ? string.Empty : null;
        }

        return prefix == OpenXmlElementContext.XmlnsPrefix ? localName : null;
    }

    /// <summary>
    /// Reports every binding made by the XML that <paramref name="reader"/> has still to read,
    /// without writing it.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> if the feature supplies, for at least one element, a prefix other than
    /// the one the element has.
    /// </returns>
    /// <exception cref="InvalidOperationException">A prefix the feature supplies is bound to another namespace.</exception>
    /// <exception cref="XmlException">The XML is not well formed, or a prefix the feature supplies is not a valid XML name.</exception>
    public bool ObserveAll(XmlReader reader)
    {
        var changesAnyPrefix = false;

        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            var prefix = reader.Prefix;

            changesAnyPrefix |= !string.Equals(ElementPrefix(prefix, reader.NamespaceURI), prefix, StringComparison.Ordinal);

            while (reader.MoveToNextAttribute())
            {
                if (DeclaredPrefix(reader.Prefix, reader.LocalName) is { } declared)
                {
                    ObserveDeclaration(declared, reader.Value);
                }
                else
                {
                    Observe(reader.Prefix, reader.NamespaceURI);
                }
            }
        }

        return changesAnyPrefix;
    }

    /// <summary>
    /// Records that the content binds <paramref name="prefix"/> to <paramref name="ns"/> by using
    /// it on an element or attribute. An unqualified name binds nothing.
    /// </summary>
    /// <exception cref="InvalidOperationException">The feature supplied the prefix for another namespace.</exception>
    public void Observe(string? prefix, string? ns)
    {
        if (string.IsNullOrEmpty(prefix)
            || string.IsNullOrEmpty(ns)
            || (ReferenceEquals(prefix, _lastObservedPrefix) && ReferenceEquals(ns, _lastObservedNamespace)))
        {
            return;
        }

        Bind(prefix!, ns!, forced: false);

        _lastObservedPrefix = prefix;
        _lastObservedNamespace = ns;
    }

    /// <summary>
    /// Records a namespace declaration on the start tag of the element last passed to
    /// <see cref="ElementPrefix"/>. An empty <paramref name="prefix"/> declares the default namespace.
    /// </summary>
    /// <exception cref="InvalidOperationException">The declaration conflicts with a prefix the feature supplied.</exception>
    public void ObserveDeclaration(string prefix, string ns)
    {
        if (prefix.Length > 0)
        {
            Observe(prefix, ns);
        }
        else if (_openStartTagDefaultNamespace is not null && !string.Equals(_openStartTagDefaultNamespace, ns, StringComparison.Ordinal))
        {
            // The one default-namespace conflict the writer cannot resolve by itself: the element is
            // written unprefixed in one namespace while its own start tag declares another as the default.
            throw Reserved(prefix, _openStartTagDefaultNamespace, ns);
        }
    }

    private static InvalidOperationException Reserved(string prefix, string suppliedFor, string boundTo)
        => new(SR.Format(ExceptionMessages.Fmt_NamespacePrefixIsReserved, prefix, suppliedFor, boundTo));

    private string? Answer(string ns)
    {
        if (_answers.TryGetValue(ns, out var answer))
        {
            return answer;
        }

        if (_feature.TryGetPrefix(ns, out var prefix))
        {
            // Tolerate a third-party feature that reports success with a null prefix.
            answer = prefix ?? string.Empty;

            if (answer.Length > 0)
            {
                XmlConvert.VerifyNCName(answer);

                // The built-in table maps xml but not xmlns, which is bound by XML Namespaces 1.0 itself.
                if (string.Equals(answer, "xmlns", StringComparison.Ordinal))
                {
                    throw Reserved(answer, ns, XmlnsNamespace);
                }

                if (Resolver.LookupNamespace(answer) is { } builtIn && !string.Equals(builtIn, ns, StringComparison.Ordinal))
                {
                    throw Reserved(answer, ns, builtIn);
                }

                Bind(answer, ns, forced: true);
            }
        }

        _answers.Add(ns, answer);

        return answer;
    }

    private void Bind(string prefix, string ns, bool forced)
    {
        if (!_bindings.TryGetValue(prefix, out var binding))
        {
            _bindings.Add(prefix, new Binding(ns, forced, other: null));
        }
        else if (string.Equals(binding.Namespace, ns, StringComparison.Ordinal))
        {
            if (forced)
            {
                if (binding.Other is not null)
                {
                    throw Reserved(prefix, ns, binding.Other);
                }

                _bindings[prefix] = new Binding(ns, forced: true, other: null);
            }
        }
        else if (binding.Forced)
        {
            throw Reserved(prefix, binding.Namespace, ns);
        }
        else if (forced)
        {
            throw Reserved(prefix, ns, binding.Namespace);
        }
        else if (binding.Other is null)
        {
            _bindings[prefix] = new Binding(binding.Namespace, forced: false, other: ns);
        }
    }

    private readonly struct Binding
    {
        public Binding(string ns, bool forced, string? other)
        {
            Namespace = ns;
            Forced = forced;
            Other = other;
        }

        public string Namespace { get; }

        /// <summary>
        /// Gets a value indicating whether the feature supplied the prefix for <see cref="Namespace"/>.
        /// </summary>
        public bool Forced { get; }

        /// <summary>
        /// Gets a second namespace the content binds the prefix to, if any. Content may rebind its own
        /// prefixes freely. This is kept so that the feature supplying the prefix later is rejected
        /// whichever of the two namespaces it is for, and the outcome does not depend on the order
        /// in which bindings are reported.
        /// </summary>
        public string? Other { get; }
    }
}
