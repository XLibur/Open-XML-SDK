// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Framework;
using DocumentFormat.OpenXml.Packaging;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;

namespace DocumentFormat.OpenXml
{
    /// <summary>
    /// Represents a base class for all root elements.
    /// </summary>
    public abstract class OpenXmlPartRootElement : OpenXmlCompositeElement
    {
        private OpenXmlElementContext? _context;
        private bool? _standaloneDeclaration;

        // Set while a write whose prefixes are already decided runs through WriteTo, so that a
        // WriteTo override in a derived class still takes part in it.
        private bool _prefixesDecided;
        private Dictionary<string, string>? _decidedDeclarations;

        /// <summary>
        /// Initializes a new instance of the OpenXmlPartRootElement class.
        /// </summary>
        protected OpenXmlPartRootElement()
        {
        }

        /// <summary>
        /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied OpenXmlPart.
        /// </summary>
        /// <param name="openXmlPart">The OpenXmlPart class.</param>
        protected OpenXmlPartRootElement(OpenXmlPart openXmlPart)
        {
            if (openXmlPart is null)
            {
                throw new ArgumentNullException(nameof(openXmlPart));
            }

            LoadFromPart(openXmlPart);
        }

        /// <summary>
        /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied outer XML.
        /// </summary>
        /// <param name="outerXml">The outer XML of the element.</param>
        protected OpenXmlPartRootElement(string outerXml)
            : base(outerXml)
        {
        }

        /// <summary>
        /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied list of child elements.
        /// </summary>
        /// <param name="childElements">All child elements.</param>
        protected OpenXmlPartRootElement(IEnumerable<OpenXmlElement> childElements)
            : base(childElements)
        {
        }

        /// <summary>
        /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied array of child elements.
        /// </summary>
        /// <param name="childElements">All child elements</param>
        protected OpenXmlPartRootElement(params OpenXmlElement[] childElements)
            : base(childElements)
        {
        }

        /// <summary>
        /// Gets the OpenXmlElementContext.
        /// </summary>
        internal override OpenXmlElementContext RootElementContext => _context ??= new(Features.GetNamespaceResolver(), Features.GetRequired<IElementMetadataFactoryFeature>());

        /// <summary>
        /// Load the DOM tree from the Open XML part.
        /// </summary>
        /// <param name="openXmlPart">The part this root element to be loaded from.</param>
        /// <exception cref="InvalidDataException">Thrown when the part contains an incorrect root element.</exception>
        internal void LoadFromPart(OpenXmlPart openXmlPart)
        {
            if (openXmlPart is null)
            {
                throw new ArgumentNullException(nameof(openXmlPart));
            }

            // Accessed before stream as it may cause the stream to reload
            var strictRelationshipFound = openXmlPart.OpenXmlPackage.StrictRelationshipFound;

            using (Stream partStream = openXmlPart.PackagePart.OpenRead())
            {
                if (partStream.Length == 0)
                {
                    // Nothing is stored to reload, so the unsaved tree is abandoned as Reload() documents.
                    openXmlPart.UnloadRootElement();
                }

                LoadFromPart(openXmlPart, partStream, strictRelationshipFound);
            }
        }

        /// <summary>
        /// Load the DOM tree from the Open XML part.
        /// </summary>
        /// <param name="openXmlPart">The part this root element to be loaded from.</param>
        /// <param name="partStream">The stream of the part.</param>
        /// <param name="strictRelationshipFound">Whether a strict relationship was found.</param>
        /// <returns>
        /// Returns true when the part stream is loaded successfully into this root element.
        /// Returns false when the part stream does not contain any xml element.
        /// </returns>
        /// <exception cref="InvalidDataException">Thrown when the part stream contains an incorrect root element.</exception>
        internal bool LoadFromPart(OpenXmlPart openXmlPart, Stream partStream, bool strictRelationshipFound)
        {
            if (partStream.Length < 4)
            {
                // The XmlReader.Read() method requires at least four bytes from the data stream in order to begin parsing.
                return false;
            }

            var events = openXmlPart.Features.Get<IPartRootEventsFeature>();
            events?.OnChange(EventType.Reloading, openXmlPart);

            var context = RootElementContext;

            // set MaxCharactersInDocument to limit the part size on loading DOM.
            context.XmlReaderSettings.MaxCharactersInDocument = openXmlPart.MaxCharactersInPart;

            context.XmlReaderSettings.DtdProcessing = DtdProcessing.Prohibit; // set to prohibit explicitly for security fix

            using (var xmlReader = XmlConvertingReaderFactory.Create(partStream, Features.GetNamespaceResolver(), context.XmlReaderSettings, strictRelationshipFound))
            {
                context.MCSettings = openXmlPart.MCSettings;

                xmlReader.Read();

                if (xmlReader.NodeType == XmlNodeType.XmlDeclaration)
                {
                    var standaloneAttribute = xmlReader.GetAttribute("standalone");
                    if (standaloneAttribute is not null)
                    {
                        _standaloneDeclaration = standaloneAttribute.Equals("yes", StringComparison.OrdinalIgnoreCase);
                    }
                }

                if (!xmlReader.EOF)
                {
                    xmlReader.MoveToContent();
                }

                if (xmlReader.EOF
                    || xmlReader.NodeType != XmlNodeType.Element
                    || !xmlReader.IsStartElement())
                {
                    // the stream does NOT contains any xml element.
                    return false;
                }

                var resolver = Features.GetNamespaceResolver();
                var qname = new OpenXmlQualifiedName(xmlReader.NamespaceURI, xmlReader.LocalName);

                if (!resolver.IsKnown(qname.Namespace) || !QName.Equals(qname))
                {
                    var elementQName = new XmlQualifiedName(xmlReader.LocalName, xmlReader.NamespaceURI).ToString();
                    var msg = SR.Format(ExceptionMessages.Fmt_PartRootIsInvalid, elementQName, XmlQualifiedName.ToString());

                    throw new InvalidDataException(msg);
                }

                // remove all children and clear all attributes
                OuterXml = string.Empty;
                var mcContextPushed = PushMcContext(xmlReader, context);
                Load(xmlReader, context.LoadMode, context);
                if (mcContextPushed)
                {
                    PopMcContext(context);
                }
            }

            events?.OnChange(EventType.Reloaded, openXmlPart);

            return true;
        }

        /// <summary>
        /// Save the DOM into the OpenXML part.
        /// </summary>
        internal void SaveToPart(OpenXmlPart openXmlPart)
        {
            if (openXmlPart is null)
            {
                throw new ArgumentNullException(nameof(openXmlPart));
            }

            var events = RaiseSaving();

            // Checked before the part is opened: opening truncates it, and a prefix the registered
            // feature cannot be given is reported while the previous content is still intact. It runs
            // after Saving, so that what a subscriber changes is checked too.
            var prefixOverride = CheckNamespacePrefixes(openXmlPart.Features, out var declarations);

            // If we're saving the existing root to the the part, we don't need to unload the root as they're already equal
            using var partStream = openXmlPart.GetStream(FileMode.Create, unloadRootOnChange: !ReferenceEquals(this, openXmlPart.PartRootElement));

            Save(partStream, prefixOverride, declarations, events);
        }

        /// <summary>
        /// Saves the DOM tree to the specified stream.
        /// </summary>
        /// <param name="stream">
        /// The stream to which to save the XML.
        /// </param>
        public void Save(Stream stream)
        {
            var events = RaiseSaving();
            var prefixOverride = CheckNamespacePrefixes(Features, out var declarations);

            Save(stream, prefixOverride, declarations, events);
        }

        private IPartRootEventsFeature? RaiseSaving()
        {
            var events = Features.Get<IPartRootEventsFeature>();
            events?.OnChange(EventType.Saving, OpenXmlPart);

            return events;
        }

        private void Save(Stream stream, NamespacePrefixOverride? prefixOverride, Dictionary<string, string>? declarations, IPartRootEventsFeature? events)
        {
            var settings = new XmlWriterSettings
            {
                CloseOutput = true,

                // We use UTF8 with no BOM as some viewers that consume documents cannot handle the BOM
                Encoding = new UTF8Encoding(false),
            };

            using (var xmlWriter = new XmlDOMTextWriter(stream, settings))
            using (var overrideWriter = prefixOverride is null ? null : new NamespacePrefixOverrideXmlWriter(xmlWriter, prefixOverride))
            {
                if (_standaloneDeclaration is not null)
                {
                    xmlWriter.WriteStartDocument(_standaloneDeclaration.Value);
                }

                WriteDecided(overrideWriter ?? (XmlWriter)xmlWriter, declarations);

                // An unparsed root written verbatim leaves the writer in its start state, where
                // WriteEndDocument throws. Under an override it is copied element by element.
                if (XmlParsed || prefixOverride is not null)
                {
                    xmlWriter.WriteEndDocument();
                }
            }

            events?.OnChange(EventType.Saved, OpenXmlPart);
        }

        /// <summary>
        /// Gets the part that is associated with the DOM tree.
        /// It returns null when the DOM tree is not associated with a part.
        /// </summary>
        public OpenXmlPart? OpenXmlPart { get; internal set; }

        /// <summary>
        /// Saves the data in the DOM tree back to the part. This method can
        /// be called multiple times and each time it is called, the stream
        /// will be flushed.
        /// </summary>
        /// <remarks>
        /// Call this method explicitly to save the changes in the DOM tree.
        /// </remarks>
        /// <exception cref="InvalidOperationException">Thrown when the tree is not associated with a part.</exception>
        public void Save()
        {
            if (OpenXmlPart is null)
            {
                throw new InvalidOperationException(ExceptionMessages.CannotSaveDomTreeWithoutAssociatedPart);
            }

            SaveToPart(OpenXmlPart);
        }

        /// <summary>
        /// Reloads the part content into an Open XML DOM tree. This method can
        /// be called multiple times and each time it is called, the tree will
        /// be reloaded and previous changes on the tree are abandoned.
        /// </summary>
        /// <exception cref="InvalidOperationException">Thrown when the tree is not associated with a part.</exception>
        public void Reload()
        {
            if (OpenXmlPart is null)
            {
                throw new InvalidOperationException(ExceptionMessages.CannotReloadDomTreeWithoutAssociatedPart);
            }

            LoadFromPart(OpenXmlPart);
        }

        /// <summary>
        /// Saves the current node to the specified XmlWriter.
        /// </summary>
        /// <param name="xmlWriter">
        /// The XmlWriter to which to save the current node.
        /// </param>
        public override void WriteTo(XmlWriter xmlWriter)
        {
            if (xmlWriter is null)
            {
                throw new ArgumentNullException(nameof(xmlWriter));
            }

            if (_prefixesDecided)
            {
                WriteToCore(xmlWriter, _decidedDeclarations);
                return;
            }

            // A prefix override is applied once for the whole part rather than per element: the
            // decorator forces the prefix as each element is written, which the writer's namespace
            // scope cannot undo, and costs a single feature lookup per save when none is registered.
            // A writer that is already the decorator carries the override of the write in progress.
            if (xmlWriter is not NamespacePrefixOverrideXmlWriter && CheckNamespacePrefixes(Features, out var declarations) is { } prefixOverride)
            {
                using var overrideWriter = new NamespacePrefixOverrideXmlWriter(xmlWriter, prefixOverride);

                WriteToCore(overrideWriter, declarations);
                return;
            }

            WriteToCore(xmlWriter, declarations: null);
        }

        /// <summary>
        /// Writes this tree with whatever prefix override <paramref name="xmlWriter"/> carries,
        /// ignoring a feature registered for the tree itself.
        /// </summary>
        internal void WriteWithWriterPrefixes(XmlWriter xmlWriter) => WriteDecided(xmlWriter, declarations: null);

        private void WriteDecided(XmlWriter xmlWriter, Dictionary<string, string>? declarations)
        {
            // Restored rather than cleared: a WriteTo override can save this root again before it
            // calls the base, and the outer write keeps its own decision.
            var outerDecided = _prefixesDecided;
            var outerDeclarations = _decidedDeclarations;

            _prefixesDecided = true;
            _decidedDeclarations = declarations;

            try
            {
                WriteTo(xmlWriter);
            }
            finally
            {
                _prefixesDecided = outerDecided;
                _decidedDeclarations = outerDeclarations;
            }
        }

        /// <summary>
        /// Creates the prefix override for one write of this tree when an
        /// <see cref="IOpenXmlNamespacePrefixFeature"/> is registered, and reports to it every prefix
        /// the tree binds, so that a prefix the feature cannot be given is rejected before anything
        /// is written. Returns <see langword="null"/> when no feature is registered.
        /// </summary>
        /// <param name="features">The features of the part being written, which hold the registered feature.</param>
        /// <param name="declarations">
        /// The namespace declarations of the descendants, which the same walk collects for
        /// <see cref="WriteNamespaceAtributes"/>.
        /// </param>
        private NamespacePrefixOverride? CheckNamespacePrefixes(IFeatureCollection features, out Dictionary<string, string>? declarations)
        {
            declarations = null;

            if (NamespacePrefixOverride.TryCreate(features) is not { } prefixOverride)
            {
                return null;
            }

            if (XmlParsed)
            {
                ReportPrefixBindings(prefixOverride);
                declarations = CollectDescendantNamespaceDeclarations(prefixOverride);
            }
            else
            {
                // Read, not parsed into a typed tree: enough to learn its prefixes, and malformed
                // XML is reported before the target is truncated.
                using var reader = NamespacePrefixOverrideXmlWriter.CreateCopyReader(new StringReader(RawOuterXml));

                prefixOverride.ObserveAll(reader);
            }

            return prefixOverride;
        }

        private void WriteToCore(XmlWriter xmlWriter, Dictionary<string, string>? declarations)
        {
            if (!XmlParsed)
            {
                WriteRawOuterXmlTo(xmlWriter);
                return;
            }

            // check the namespace mapping defined in this node first. because till now xmlWriter don't know the mapping defined in the current node.
            var prefix = LookupNamespaceLocal(NamespaceUri);

            // if not defined in the current node, try the xmlWriter
            if (Parent is not null && prefix.IsNullOrEmpty())
            {
                prefix = xmlWriter.LookupPrefix(NamespaceUri);
            }

            // if xmlWriter didn't find it, it means the node is constructed by user and is not in the tree yet
            // in this case, we use the predefined prefix
            if (prefix.IsNullOrEmpty())
            {
                prefix = Features.GetNamespaceResolver().LookupPrefix(QName.Namespace.Uri);
            }

            xmlWriter.WriteStartElement(prefix, LocalName, NamespaceUri);

            // fix bug #225919, write out all namespace into to root
            WriteNamespaceAtributes(xmlWriter, declarations);
            WriteAttributesTo(xmlWriter);

            if (HasChildren || !string.IsNullOrEmpty(InnerText))
            {
                WriteContentTo(xmlWriter);
                xmlWriter.WriteFullEndElement();
            }
            else
            {
                xmlWriter.WriteEndElement();
            }
        }

        private void WriteNamespaceAtributes(XmlWriter xmlWrite, Dictionary<string, string>? declarations)
        {
            if (WriteAllNamespaceOnRoot)
            {
                foreach (var namespacePair in declarations ?? CollectDescendantNamespaceDeclarations(prefixOverride: null))
                {
                    if (!namespacePair.Key.IsNullOrEmpty())
                    {
                        if (NamespaceDeclField is not null &&
                            string.IsNullOrEmpty(LookupPrefixLocal(namespacePair.Value)) &&
                            string.IsNullOrEmpty(LookupNamespaceLocal(namespacePair.Key)))
                        {
                            xmlWrite.WriteAttributeString(OpenXmlElementContext.XmlnsPrefix, namespacePair.Key, OpenXmlElementContext.XmlnsUri, namespacePair.Value);
                        }
                    }
                }
            }
        }

        private Dictionary<string, string> CollectDescendantNamespaceDeclarations(NamespacePrefixOverride? prefixOverride)
        {
            var namespaces = new Dictionary<string, string>();

            foreach (OpenXmlElement element in Descendants())
            {
                if (prefixOverride is not null)
                {
                    element.ReportPrefixBindings(prefixOverride);
                }

                if (element.NamespaceDeclField is not null)
                {
                    foreach (var item in element.NamespaceDeclField)
                    {
                        if (!namespaces.ContainsKey(item.Key))
                        {
                            namespaces.Add(item.Key, item.Value);
                        }
                    }
                }
            }

            return namespaces;
        }

        /// <summary>
        /// Gets a value indicating whether the Save method will try write all namespace declaration on the root element.
        /// </summary>
        internal virtual bool WriteAllNamespaceOnRoot => true;
    }
}
