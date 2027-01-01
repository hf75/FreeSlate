using System.Xml;
using System.Xml.XPath;

namespace FreeSlate.Opc;

/// <summary>
/// A document as an XPath goes through it, each step counted: a path of a few words (//*[//*[//*]]) goes through a small document
/// without end, and nothing else could stop it.
/// </summary>
sealed class BoundedNavigator(XPathNavigator inner, BoundedNavigator.Steps steps) : XPathNavigator
{
    /// <summary>How many steps may still be made.</summary>
    public sealed class Steps(long left)
    {
        /// <summary>How many are left; less than none where a path wanted more.</summary>
        public long Left { get; private set; } = left;

        /// <exception cref="XPathException">There were enough.</exception>
        public void Take(long count = 1)
        {
            if ((Left -= count) < 0)
                throw new XPathException("The path goes through more of the document than there is room for.");
        }
    }

    readonly XPathNavigator inner = inner;

    bool Step()
    {
        steps.Take();
        return true;
    }

    public override string BaseURI => inner.BaseURI;
    public override bool IsEmptyElement => inner.IsEmptyElement;
    public override string LocalName => inner.LocalName;
    public override string Name => inner.Name;
    public override string NamespaceURI => inner.NamespaceURI;
    public override XmlNameTable NameTable => inner.NameTable;
    public override XPathNodeType NodeType => inner.NodeType;
    public override string Prefix => inner.Prefix;
    public override object? UnderlyingObject => inner.UnderlyingObject;

    /// <summary>The text of the node; an element's is put together of all that lies in it.</summary>
    public override string Value
    {
        get
        {
            var value = inner.Value;
            steps.Take(1 + value.Length / 16);
            return value;
        }
    }

    public override XPathNavigator Clone() => new BoundedNavigator(inner.Clone(), steps);
    public override bool IsSamePosition(XPathNavigator other) => other is BoundedNavigator bounded && inner.IsSamePosition(bounded.inner);
    public override bool MoveTo(XPathNavigator other) => Step() && other is BoundedNavigator bounded && inner.MoveTo(bounded.inner);
    public override bool MoveToFirstAttribute() => Step() && inner.MoveToFirstAttribute();
    public override bool MoveToNextAttribute() => Step() && inner.MoveToNextAttribute();
    public override bool MoveToFirstNamespace(XPathNamespaceScope namespaceScope) => Step() && inner.MoveToFirstNamespace(namespaceScope);
    public override bool MoveToNextNamespace(XPathNamespaceScope namespaceScope) => Step() && inner.MoveToNextNamespace(namespaceScope);
    public override bool MoveToFirstChild() => Step() && inner.MoveToFirstChild();
    public override bool MoveToNext() => Step() && inner.MoveToNext();
    public override bool MoveToPrevious() => Step() && inner.MoveToPrevious();
    public override bool MoveToParent() => Step() && inner.MoveToParent();

    /// <summary>No document says here which of its attributes are names of elements.</summary>
    public override bool MoveToId(string id) => false;
}
