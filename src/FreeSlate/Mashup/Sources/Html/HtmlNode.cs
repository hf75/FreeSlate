using System.Text;

namespace FreeSlate.Mashup.Html;

/// <summary>What a page consists of: elements, and the texts in them. Comments are left out.</summary>
abstract class HtmlNode
{
    /// <summary>The element it stands in; null for the uppermost and for what was taken out.</summary>
    public HtmlElement? Parent { get; internal set; }

    /// <summary>Its place among the nodes of that element.</summary>
    internal int Place { get; set; }

    /// <summary>What follows it there.</summary>
    public HtmlNode? Next => Parent is { } parent && Place + 1 < parent.Children.Count ? parent.Children[Place + 1] : null;
}

sealed class HtmlText(string text) : HtmlNode
{
    readonly StringBuilder text = new(text);
    string? all;

    public string Text => all ??= text.ToString();

    public void Add(string more) => (_, all) = (text.Append(more), null);
}

/// <summary>An element: its name, in small letters but in drawings (svg), its attributes and what is in it.</summary>
sealed class HtmlElement(string name, IReadOnlyList<(string Name, string Value)> attributes, HtmlSpace space = HtmlSpace.Html) : HtmlNode
{
    readonly List<(string Name, string Value)> attributes = [.. attributes];
    readonly List<HtmlNode> children = [];

    public string Name { get; } = name;
    public HtmlSpace Space { get; } = space;
    public IReadOnlyList<(string Name, string Value)> Attributes => attributes;
    public IReadOnlyList<HtmlNode> Children => children;

    /// <summary>The value of an attribute; null where it has none of the name.</summary>
    public string? Attribute(string name)
    {
        foreach (var (known, value) in attributes)
        {
            if (known == name)
                return value;
        }
        return null;
    }

    public void AddAttribute(string name, string value)
    {
        if (Attribute(name) == null)
            attributes.Add((name, value));
    }

    public void Add(HtmlNode node) => Insert(children.Count, node);

    public void Insert(int place, HtmlNode node)
    {
        node.Parent?.Remove(node);
        children.Insert(place, node);
        node.Parent = this;
        for (var i = place; i < children.Count; i++)
            children[i].Place = i;
    }

    public void Remove(HtmlNode node)
    {
        children.RemoveAt(node.Place);
        for (var i = node.Place; i < children.Count; i++)
            children[i].Place = i;
        node.Parent = null;
    }

    /// <summary>Hands all that is in it over to another element.</summary>
    public void Give(HtmlElement other)
    {
        foreach (var child in children)
        {
            child.Parent = other;
            child.Place = other.children.Count;
            other.children.Add(child);
        }
        children.Clear();
    }

    /// <summary>All that lies in it, in the order of the page; it does not go deeper with the program's stack than with a small page.</summary>
    public IEnumerable<HtmlNode> All
    {
        get
        {
            HtmlNode node = this;
            while (true)
            {
                if (node is HtmlElement { Children.Count: > 0 } element)
                    node = element.Children[0];
                else
                {
                    while (node != this && node.Next == null)
                        node = node.Parent!;
                    if (node == this)
                        yield break;
                    node = node.Next!;
                }
                yield return node;
            }
        }
    }

    /// <summary>The elements in it, on all levels.</summary>
    public IEnumerable<HtmlElement> Elements => All.OfType<HtmlElement>();

    /// <summary>The text of all that is in it, as it stands on the page.</summary>
    public string Text
    {
        get
        {
            if (children is [HtmlText only])
                return only.Text;
            var text = new StringBuilder();
            foreach (var node in All)
            {
                if (node is HtmlText part)
                    text.Append(part.Text);
            }
            return text.ToString();
        }
    }

    public override string ToString() => "<" + Name + ">";
}

/// <summary>The language an element belongs to.</summary>
enum HtmlSpace { Html, Svg, Math }
