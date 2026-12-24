using System.Xml;
using System.Xml.XPath;
using FreeSlate.Vba;
using FreeSlate.Xlsx.CustomXml;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// A node of a custom XML part: an element, an attribute, a text. The numbers of the errors are Excel's (measured); a node that was deleted still says its name and its kind, and nothing else.
/// </summary>
sealed class XmlNodeObject(XmlSource source, XmlNode node, VbaObject? from = null) : ExcelObject
{
    const int Element = 1, Attribute = 2, Text = 3, CData = 4, Instruction = 7, Comment = 8, Document = 9;
    const string Making = "[Name As String], [NamespaceURI As String], [NodeType As MsoCustomXMLNodeType = 1], [NodeValue As String]";

    /// <summary>-2147467259: what is no XPath, or finds no nodes but a number or a text.</summary>
    const int NoPath = -2147467259;

    /// <summary>The numbers of Excel's errors about nodes.</summary>
    const int NotBefore = -536602619, NotMade = -536602618, NoChildren = -536602615, NoSubtree = -536602613, NoValue = -536602612, NotRemoved = -536602611, NotReplaced = -536602610, Fixed = -536602597, FixedToo = -536602596;

    public static readonly VbaType Described = VbaType.Of<XmlNodeObject>("CustomXMLNode", t =>
    {
        t.Get("BaseName As String", o => o.Node switch { XmlText => "#text", XmlProcessingInstruction or XmlCDataSection or XmlComment or XmlDocument => o.Node.Name, _ => o.Node.LocalName });
        t.Get("NamespaceURI As String", o => o.There.NamespaceURI);
        t.Get("NodeType As MsoCustomXMLNodeType", o => o.Kind);
        t.Property("NodeValue As String", o => o.There is XmlElement or XmlDocument ? CustomXmlTree.Write(o.There) : o.Node.Value ?? "", (o, value) => o.SetValue(value.ToText()));
        t.Property("Text As String", o => o.IsThere ? CustomXmlTree.TextOf(o.Node) : throw new VbaException(-2147467261, "Automation error: invalid pointer."), (o, value) => o.SetText(value.ToText()));
        t.Get("XML As String", o => CustomXmlTree.Write(o.There));
        t.Get("XPath As String", o => o.Source.Tree.PathOf(o.There));
        t.Get("Attributes As CustomXMLNodes", o => new XmlNodesObject(o.Source, CustomXmlTree.Attributes(o.There), o));
        t.Get("ChildNodes As CustomXMLNodes", o => o.There is XmlAttribute ? null : new XmlNodesObject(o.Source, CustomXmlTree.Children(o.Node), o));
        t.Get("FirstChild As CustomXMLNode", o => o.Of(CustomXmlTree.Children(o.There).FirstOrDefault()));
        t.Get("LastChild As CustomXMLNode", o => o.Of(CustomXmlTree.Children(o.There).LastOrDefault()));
        t.Get("NextSibling As CustomXMLNode", o => o.Of(o.There is XmlAttribute ? null : o.Node.NextSibling));
        t.Get("PreviousSibling As CustomXMLNode", o => o.Of(o.There is XmlAttribute || o.Node.PreviousSibling is XmlDeclaration ? null : o.Node.PreviousSibling));
        t.Get("ParentNode As CustomXMLNode", o => o.Of(o.There is XmlAttribute attribute ? attribute.OwnerElement : o.Node.ParentNode));
        t.Get("OwnerDocument As Object", o => o.Parent is { } ? new WorkbookObject(o.Source.Book) : null);
        t.Get("OwnerPart As CustomXMLPart", o => new XmlPartObject(o.Source));
        t.Method("HasChildNodes As Boolean", o => o.There is XmlAttribute || CustomXmlTree.Children(o.Node).Count > 0);

        t.Method($"AppendChildNode({Making})", (o, a) => o.Insert(o.Made(a, 0), null, false));
        t.Method("AppendChildSubtree(XML As String)", (o, a) => o.Insert(o.Subtree(a[0].ToText()), null, false));
        t.Method($"InsertNodeBefore({Making}, [NextSibling As CustomXMLNode])", (o, a) => o.Insert(o.Made(a, 0), a.Object<XmlNodeObject>(4), true));
        t.Method("InsertSubtreeBefore(XML As String, [NextSibling As CustomXMLNode])", (o, a) => o.Insert(o.Subtree(a[0].ToText()), a.Object<XmlNodeObject>(1), true));
        t.Method("RemoveChild(Child As CustomXMLNode)", (o, a) =>
        {
            var child = a.Object<XmlNodeObject>(0) ?? throw ExcelErrors.Invalid();
            if (!o.IsOver(child))
                throw XmlSource.Failed(NotRemoved, "The node to remove is no child of this one.");
            child.Delete();
        });
        t.Method("Delete", o => o.Delete());
        t.Method($"ReplaceChildNode(OldNode As CustomXMLNode, {Making})", (o, a) => o.Replace(a.Object<XmlNodeObject>(0) ?? throw ExcelErrors.Invalid(), o.Made(a, 1)));
        t.Method("ReplaceChildSubtree(XML As String, OldNode As CustomXMLNode)", (o, a) => o.Replace(a.Object<XmlNodeObject>(1) ?? throw ExcelErrors.Invalid(), o.Subtree(a[0].ToText())));
        t.Method("SelectNodes(XPath As String) As CustomXMLNodes", (o, a) => new XmlNodesObject(o.Source, Select(o.Source, o.There, a[0].ToText()), o));
        t.Method("SelectSingleNode(XPath As String) As CustomXMLNode", (o, a) => o.Of(Select(o.Source, o.There, a[0].ToText()).FirstOrDefault()));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => ExcelApplication.Of(source.Book);

    /// <summary>What it was asked of: a node, a collection of nodes, or the part (measured).</summary>
    public override VbaObject? Parent => from ?? new XmlPartObject(source);

    XmlSource Source => source;

    public XmlNode Node => node;

    /// <summary>Whether the node is still part of its XML.</summary>
    bool IsThere
    {
        get
        {
            var at = node;
            while (at is not (null or XmlDocument))
                at = at is XmlAttribute attribute ? attribute.OwnerElement : at.ParentNode;
            return at != null;
        }
    }

    XmlNode There => IsThere ? node : throw ExcelErrors.Deleted();

    int Kind => node switch { XmlElement => Element, XmlAttribute => Attribute, XmlCDataSection => CData, XmlProcessingInstruction => Instruction, XmlComment => Comment, XmlDocument => Document, _ => Text };

    XmlNodeObject? Of(XmlNode? other) => other == null ? null : new XmlNodeObject(source, other, this);

    /// <summary>The nodes an XPath finds.</summary>
    public static List<XmlNode> Select(XmlSource source, XmlNode from, string path)
    {
        try
        {
            return path.Length == 0 ? throw XmlSource.Failed(NoPath, "There is no XPath.") : source.Tree.Select(from, path);
        }
        catch (Exception e) when (e is XPathException or ArgumentException)
        {
            throw XmlSource.Failed(NoPath, e.Message);
        }
    }

    void SetValue(string value)
    {
        if (There is XmlElement or XmlDocument)
            throw XmlSource.Failed(NoValue, "Elements have no value of their own: their text is set instead.");
        node.Value = Said(value, node);
        source.Touch(node);
    }

    void SetText(string value)
    {
        if (There is not XmlElement element)
        {
            SetValue(value);
            return;
        }
        if (source.IsBuiltIn && element == source.Tree.Root)
            throw XmlSource.Failed(FixedToo, "Nothing is added to what all workbooks say of themselves.");
        while (element.FirstChild is { } child)
            element.RemoveChild(child);
        element.IsEmpty = false;
        if (value.Length > 0)
            element.AppendChild(element.OwnerDocument.CreateTextNode(Said(value, null)));
        source.Touch(element);
    }

    /// <summary>A text as XML can have it: characters no XML has are refused, and what would end a comment or an instruction there.</summary>
    static string Said(string text, XmlNode? within)
    {
        try
        {
            XmlConvert.VerifyXmlChars(text);
        }
        catch (XmlException e)
        {
            throw XmlSource.Failed(NotMade, e.Message);
        }
        if (within is XmlComment && (text.Contains("--") || text.EndsWith('-')) || within is XmlProcessingInstruction && text.Contains("?>"))
            throw XmlSource.Failed(NotMade, "The text would end the node before its end.");
        return CustomXmlTree.Lines(text);
    }

    /// <summary>The node four arguments describe, not yet in any XML.</summary>
    XmlNode Made(VbaArguments a, int first) => Made(a.Text(first) ?? "", a.Text(first + 1) ?? "", a.Whole(first + 2, Element), a.Text(first + 3) ?? "");

    public XmlNode Made(string name, string uri, int type, string value)
    {
        var tree = source.Tree;
        var document = tree.Document;
        try
        {
            switch (type)
            {
                case Element:
                    // A name with a prefix needs a namespace (measured).
                    var (prefix, local) = name.Split(':') is [var before, var after] && uri.Length > 0 ? (XmlConvert.VerifyNCName(before), after) : ("", name);
                    var element = document.CreateElement(prefix, XmlConvert.VerifyNCName(local), uri);
                    if (value.Length > 0)
                        element.AppendChild(document.CreateTextNode(Said(value, null)));
                    return element;
                case Attribute:
                    var attribute = document.CreateAttribute(uri.Length == 0 ? "" : tree.Own(uri), XmlConvert.VerifyNCName(name), uri);
                    attribute.Value = Said(value, null);
                    return attribute;
                case Text:
                    return document.CreateTextNode(Said(value, null));
                case CData:
                    return document.CreateCDataSection(Said(value, null));
                case Instruction:
                    var instruction = document.CreateProcessingInstruction(XmlConvert.VerifyNCName(name), "");
                    instruction.Value = Said(value, instruction);
                    return instruction;
                case Comment:
                    var comment = document.CreateComment("");
                    comment.Value = Said(value, comment);
                    return comment;
            }
        }
        catch (Exception e) when (e is XmlException or ArgumentException)
        {
            throw XmlSource.Failed(NotMade, e.Message);
        }
        throw XmlSource.Failed(NotMade, "There is no node of this kind.");
    }

    XmlNode Subtree(string xml) => source.Tree.Subtree(xml, CustomXmlTree.Depth(There) + 1) ?? throw XmlSource.Failed(NoSubtree, "The XML is not one element with all it holds.");

    /// <summary>Whether a node is a child or an attribute of this one.</summary>
    bool IsOver(XmlNodeObject child) => (child.Node is XmlAttribute attribute ? attribute.OwnerElement : child.Node.ParentNode) is { } parent && parent == There;

    /// <summary>Puts a node into this one, before another or behind all there are.</summary>
    /// <param name="made">The node.</param>
    /// <param name="next">The node it comes before; null for the end.</param>
    /// <param name="checks">Whether the other has to be a child; attributes have no order, and what is named for them does not count.</param>
    public void Insert(XmlNode made, XmlNodeObject? next, bool checks)
    {
        if (source.IsBuiltIn)
            throw XmlSource.Failed(FixedToo, "Nothing is added to what all workbooks say of themselves.");
        if (There is not XmlElement parent)
            throw XmlSource.Failed(NoChildren, "Only elements have nodes within.");
        if (made is XmlAttribute attribute)
        {
            if (parent.GetAttributeNode(made.LocalName, made.NamespaceURI) is { } there)
            {
                // The attribute there goes to the end, though nothing comes of the call (measured).
                parent.Attributes.Append(there);
                throw XmlSource.Failed(NotMade, "The element has an attribute of this name.");
            }
            parent.Attributes.Append(attribute);
        }
        else
        {
            if (checks && next != null && next.Node.ParentNode != parent)
                throw XmlSource.Failed(NotBefore, "The node to come before is no child of this one.");
            if (CustomXmlTree.Depth(parent) >= CustomXmlTree.MaxDepth)
                throw XmlSource.Failed(NotMade, "The elements lie too deeply in each other.");
            if (made is XmlText or XmlCDataSection)
                source.Tree.Text(parent, (XmlCharacterData)made, next?.Node);
            else
                parent.InsertBefore(made, next?.Node);
        }
        source.Tree.Remember(made is XmlAttribute ? parent : made);
        source.Touch(parent);
    }

    void Replace(XmlNodeObject old, XmlNode made)
    {
        if (source.IsBuiltIn)
            throw XmlSource.Failed(FixedToo, "Nothing is changed in what all workbooks say of themselves but the texts.");
        if (!IsOver(old) || old.Node is XmlAttribute != made is XmlAttribute)
            throw XmlSource.Failed(NotReplaced, "The node to replace is no child of this one.");
        var parent = There;
        if (parent is XmlDocument && made is not XmlElement && old.Node is XmlElement)
            throw XmlSource.Failed(NoChildren, "XML has one element that holds all others.");
        if (old.Node is XmlAttribute had)
        {
            if (parent.Attributes!.Cast<XmlAttribute>().Any(a => a != had && a.LocalName == made.LocalName && a.NamespaceURI == made.NamespaceURI))
                throw XmlSource.Failed(NotMade, "The element has an attribute of this name.");
            parent.Attributes!.InsertBefore((XmlAttribute)made, had);
            parent.Attributes.Remove(had);
        }
        else
        {
            var next = old.Node.NextSibling;
            parent.RemoveChild(old.Node);
            if (made is XmlText or XmlCDataSection)
                source.Tree.Text(parent, (XmlCharacterData)made, next);
            else
                parent.InsertBefore(made, next);
        }
        source.Tree.Remember(made is XmlAttribute ? parent : made);
        source.Touch(parent);
    }

    void Delete()
    {
        if (source.IsBuiltIn)
            throw XmlSource.Failed(Fixed, "Nothing is deleted from what all workbooks say of themselves.");
        switch (There)
        {
            case XmlAttribute { OwnerElement: { } owner } attribute:
                owner.Attributes.Remove(attribute);
                source.Touch(owner);
                break;
            case { ParentNode: XmlElement parent }:
                var (left, right) = (node.PreviousSibling, node.NextSibling);
                parent.RemoveChild(node);
                source.Tree.Join(parent, left, right);
                if (parent.FirstChild == null)
                    parent.IsEmpty = true;
                source.Touch(parent);
                break;
            case { ParentNode: XmlDocument document } when node is not XmlElement:
                document.RemoveChild(node);
                source.Touch(document);
                break;
            default:
                throw XmlSource.Failed(-2147024809, "XML has one element that holds all others.");
        }
    }
}

/// <summary>Nodes of a custom XML part: those within one or those an XPath found, as they were when somebody asked.</summary>
sealed class XmlNodesObject(XmlSource source, List<XmlNode> nodes, VbaObject? parent) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<XmlNodesObject>("CustomXMLNodes", t =>
    {
        t.Get("Count As Long", o => o.Nodes.Count);
        t.Get("Item(Index As Long) As CustomXMLNode", (o, a) => ArgumentReading.Place(a[0], o.Nodes.Count) is >= 0 and var place ? new XmlNodeObject(o.Source, o.Nodes[place], o) : throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(o => o.Nodes.Select(n => new XmlNodeObject(o.Source, n, o)));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => ExcelApplication.Of(source.Book);

    public override VbaObject? Parent => parent;

    XmlSource Source => source;

    List<XmlNode> Nodes => nodes;
}
