// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#if FEATURE_ASYNC_SAX_XML
using System.Text;
using System.Threading.Tasks;
#endif
using System.Xml;

namespace DocumentFormat.OpenXml
{
    /// <summary>
    /// An <see cref="XmlWriter"/> that forwards every call to an inner writer, so that a decorator
    /// only has to override the calls it intercepts.
    /// </summary>
    /// <remarks>
    /// <see cref="XmlWriter.WriteNode(XmlReader, bool)"/> and <see cref="XmlWriter.WriteAttributes"/>
    /// are deliberately not forwarded. The base implementations call back into this writer's own
    /// members, which is what lets a decorator see a copied node; forwarding them to the inner
    /// writer would bypass every override.
    /// </remarks>
    internal abstract class ForwardingXmlWriter : XmlWriter
    {
        protected ForwardingXmlWriter(XmlWriter inner)
        {
            Inner = inner;
        }

        /// <summary>
        /// Gets the writer that calls are forwarded to.
        /// </summary>
        protected XmlWriter Inner { get; }

        public override WriteState WriteState => Inner.WriteState;

        public override XmlWriterSettings? Settings => Inner.Settings;

        public override string? XmlLang => Inner.XmlLang;

        public override XmlSpace XmlSpace => Inner.XmlSpace;

        public override void Flush() => Inner.Flush();

        public override string? LookupPrefix(string ns) => Inner.LookupPrefix(ns);

        public override void WriteBase64(byte[] buffer, int index, int count) => Inner.WriteBase64(buffer, index, count);

        public override void WriteCData(string? text) => Inner.WriteCData(text);

        public override void WriteCharEntity(char ch) => Inner.WriteCharEntity(ch);

        public override void WriteChars(char[] buffer, int index, int count) => Inner.WriteChars(buffer, index, count);

        public override void WriteComment(string? text) => Inner.WriteComment(text);

        public override void WriteDocType(string name, string? pubid, string? sysid, string? subset) => Inner.WriteDocType(name, pubid, sysid, subset);

        public override void WriteEndAttribute() => Inner.WriteEndAttribute();

        public override void WriteEndDocument() => Inner.WriteEndDocument();

        public override void WriteEndElement() => Inner.WriteEndElement();

        public override void WriteEntityRef(string name) => Inner.WriteEntityRef(name);

        public override void WriteFullEndElement() => Inner.WriteFullEndElement();

        public override void WriteProcessingInstruction(string name, string? text) => Inner.WriteProcessingInstruction(name, text);

        public override void WriteRaw(string data) => Inner.WriteRaw(data);

        public override void WriteRaw(char[] buffer, int index, int count) => Inner.WriteRaw(buffer, index, count);

        public override void WriteStartAttribute(string? prefix, string localName, string? ns) => Inner.WriteStartAttribute(prefix, localName, ns);

        public override void WriteStartDocument() => Inner.WriteStartDocument();

        public override void WriteStartDocument(bool standalone) => Inner.WriteStartDocument(standalone);

        public override void WriteStartElement(string? prefix, string localName, string? ns) => Inner.WriteStartElement(prefix, localName, ns);

        public override void WriteString(string? text) => Inner.WriteString(text);

        public override void WriteSurrogateCharEntity(char lowChar, char highChar) => Inner.WriteSurrogateCharEntity(lowChar, highChar);

        public override void WriteWhitespace(string? ws) => Inner.WriteWhitespace(ws);

        public override void Close() => Inner.Close();

#if FEATURE_ASYNC_SAX_XML
        private StringBuilder? _attributeValue;
        private string? _attributePrefix;
        private string? _attributeLocalName;
        private string? _attributeNamespace;

        public override Task FlushAsync() => Inner.FlushAsync();

        public override Task WriteBase64Async(byte[] buffer, int index, int count) => Inner.WriteBase64Async(buffer, index, count);

        public override Task WriteCDataAsync(string? text) => Inner.WriteCDataAsync(text);

        public override Task WriteCharEntityAsync(char ch) => Inner.WriteCharEntityAsync(ch);

        public override Task WriteCharsAsync(char[] buffer, int index, int count) => Inner.WriteCharsAsync(buffer, index, count);

        public override Task WriteCommentAsync(string? text) => Inner.WriteCommentAsync(text);

        public override Task WriteDocTypeAsync(string name, string? pubid, string? sysid, string? subset) => Inner.WriteDocTypeAsync(name, pubid, sysid, subset);

        public override Task WriteEndDocumentAsync() => Inner.WriteEndDocumentAsync();

        public override Task WriteEndElementAsync() => Inner.WriteEndElementAsync();

        public override Task WriteEntityRefAsync(string name) => Inner.WriteEntityRefAsync(name);

        public override Task WriteFullEndElementAsync() => Inner.WriteFullEndElementAsync();

        public override Task WriteProcessingInstructionAsync(string name, string? text) => Inner.WriteProcessingInstructionAsync(name, text);

        public override Task WriteRawAsync(string data) => Inner.WriteRawAsync(data);

        public override Task WriteRawAsync(char[] buffer, int index, int count) => Inner.WriteRawAsync(buffer, index, count);

        public override Task WriteStartDocumentAsync() => Inner.WriteStartDocumentAsync();

        public override Task WriteStartDocumentAsync(bool standalone) => Inner.WriteStartDocumentAsync(standalone);

        public override Task WriteStartElementAsync(string? prefix, string localName, string? ns) => Inner.WriteStartElementAsync(prefix, localName, ns);

        public override Task WriteSurrogateCharEntityAsync(char lowChar, char highChar) => Inner.WriteSurrogateCharEntityAsync(lowChar, highChar);

        public override Task WriteWhitespaceAsync(string? ws) => Inner.WriteWhitespaceAsync(ws);

        public override Task WriteStringAsync(string? text)
        {
            if (_attributeLocalName is null)
            {
                return Inner.WriteStringAsync(text);
            }

            _attributeValue!.Append(text);
            return Task.CompletedTask;
        }

        // XmlWriter.WriteAttributeStringAsync is not virtual. It calls the two protected members
        // below, and a protected member cannot be called on another instance, so the attribute is
        // held here and forwarded whole once it ends.
        protected override Task WriteStartAttributeAsync(string? prefix, string localName, string? ns)
        {
            _attributePrefix = prefix;
            _attributeLocalName = localName;
            _attributeNamespace = ns;
            (_attributeValue ??= new StringBuilder()).Clear();

            return Task.CompletedTask;
        }

        protected override Task WriteEndAttributeAsync()
        {
            var localName = _attributeLocalName!;
            _attributeLocalName = null;

            return WriteAttributeAsync(_attributePrefix, localName, _attributeNamespace, _attributeValue!.ToString());
        }

        /// <summary>
        /// Writes one complete attribute that was started through an asynchronous call.
        /// </summary>
        protected virtual Task WriteAttributeAsync(string? prefix, string localName, string? ns, string value)
            => Inner.WriteAttributeStringAsync(prefix, localName, ns, value);
#endif
    }
}
