# Forma: SmartArt definitions of our own

159 layouts, 38 color schemes and 14 styles for diagrams made with FreeSlate. Each has the short name of one of Office's
definitions and says the same ("steps in a row with arrows"), so that the same points suit both; shapes, proportions,
colors, titles and descriptions are ours. PowerPoint and Word lay the diagrams out, edit and save them like their own.

## Building

```
python build.py                        writes src/FreeSlate/Resources/smartArtDefs.bin
python build.py <folder>               writes the definitions as files, to look at them
python build.py <folder> lists,trees   the same with the layouts of these modules only
```

It takes Python 3.12 or newer and no packages. Where `lint.py` finds a fault, nothing is written into the engine.

| File | Content |
|---|---|
| `catalog.py` | what every layout says: short name, sample, titles and descriptions in German and English, category, whether it numbers its points, how many it takes on each level |
| `office.py` | what Office calls the definitions of the same meaning: its ids, and the order of its lists, in which the engine gives ours |
| `processes.py`, `timelines.py`, `lists.py`, `cards.py`, `circles.py`, `relations.py`, `trees.py`, `pictures.py` | the recipes, one function a layout |
| `flows.py` | rows, columns, grids, rings and fixed arrangements; arrows, lines and arcs between their units |
| `kit.py` | layout nodes, loops, choices, sizes and texts; it keeps the rules below, so that a recipe cannot break them |
| `palettes.py`, `styles.py` | the color schemes and the styles |
| `lint.py` | tells what Office would pass over without a word |

## A recipe

```python
@recipe("process1")
def process1(s):
    begin(s); sizes(s, "step")
    flow = row(s, "step", ratio=.62, gap=.36, link=arrow())
    flow.words("node1", "all", *LEAF)
    flow.close()
```

`row` puts units side by side, .62 as high as wide and .36 of their width apart, with an arrow in between. `words` makes
the unit one shape with the words of the point and its subpoints; `node1` is the label by which color scheme and style find
the shape. `sizes` gives all steps one font size, as large as fits. Units of several shapes are a `card`, whose parts are
placed in fractions of it. Sizes are short sentences: `card.h = .6 card.w`, `*title.font == 65` (`*`: at any depth),
`body.w <= .8 w`.

A layout beyond Office's 159 needs a line in `catalog.py`, a place in one of its categories and a recipe.

## What Office asks of a definition

Office passes over a definition it dislikes without a word and draws its plain block list, or nothing at all. The schema
says little about what it dislikes. This was measured in PowerPoint and Word (Microsoft 365, December 2026) with some
thousand diagrams:

**To be taken at all**

- Every name in a file (layout nodes, loops, choices and their branches) is used once.
- A layout node has one list of sizes: in the node itself, or complete in every branch of one choice. Sizes in a choice
  within a choice make the whole definition fail. Algorithms may stand there, and in a choice of their own beside the one
  with the sizes.
- A shape that holds nothing has the algorithm `sp`; an empty `composite` makes the whole diagram vanish. A node that shows
  no words says so with an empty `presOf`.
- Labels are those Office's own color schemes have (`styles.LABELS`); in a color scheme or style that lacks one, its shapes
  have no color.
- Unknown names of sizes, a value `sp` at the root of a tree, and a font size tied to a node this diagram does not have can
  make it fail.
- PowerPoint keeps a definition by its `uniqueId` until it is closed: a trial needs a new id each time.

**Sizes**

- In a line the parent gives a unit one side. A unit that is one shape gives itself the other; a composite takes its
  proportions from `ar`. A `snake` needs both sides from the parent. `fallback="2D"` keeps the proportions when a row shrinks.
- Bounds (`lte`, `gte`) in a composite's list: one of a width by the width or of a height by the height holds for all
  children. One across, a height by the width, and every lower bound hold only for the first child they really change;
  bounds on places or by another child's size hold nothing. Bounds in a child's own list and those of a line hold always.
- A bound does not reach the sizes derived from the bounded one, and none in the list of another ancestor.
- A font size is handed on by one step only: tie each to each. A share of a font size is rounded to whole points. Bodies
  start at their share of the title (`sizes`), or Office raises the title instead of lowering them.
- Texts that grow with their words (`words(grows=True)`) get the largest whole font size with which the grown texts fit
  the line. They grow in steps of 1/32 of the height they began with up to twice of it, of 1/16 up to four times, of 1/8 up
  to eight times.
- Office fits the words of a row before a column of rows shrinks the row: give rows a height by their number.
- A layout that mixes shares of the width and of the height comes apart in flat or tall frames. Give such an arrangement
  proportions (`stage(…, ar=WIDE)`).

**Shapes**

- A composite whose shapes stick out of its box is scaled down until they fit. Lines and grids count what the shapes really
  cover, not the box: `card(canvas=True)` makes a card count as full.
- Shapes turned by a quarter are given the size of the box one sees. Words stay upright with `autoTxRot="none"`.
- Of two shapes with the same words, one seen and one hidden, Office makes one: the words keep to the room of the hidden one
  (`plate`).
- Shapes lie over one another in the order of the nodes. When a group is done, its children with a negative `zOrderOff`
  move down by that many nodes through everything drawn so far, those with a positive one up, to the end of the group at
  most. `chOrder="t"` at the root turns the whole order round.
- A link joins the shapes `srcNode` and `dstNode` name; where the parent has no shape of that name, its own.

**Colors**

- Every label goes through its own colors in the order its shapes are made. Within a unit a label is used once, or the units
  come out in changing colors.
- The filled color schemes leave the color of the letters on a face open; the style decides it, white or, where it makes the
  faces pale, black. Outlines show only where the style names a line of the theme.

**Numbers**

- The number of a point is the text of the transition behind it. The definition asks for it in an extension
  (`autoBuNodeInfoLst`, [MS-ODRAWXML] 2.28). Office writes the numbers when a diagram is edited in its window; when it opens
  a file it does not fill in missing ones, so whoever makes the points writes them too.

## How the set was checked

Every layout was drawn by PowerPoint with fifteen sets of points (1 to 12 points, subpoints, points with and without them,
trees, long texts), in flat and in tall frames too, and by Word with nine, and compared with FreeSlate's own engine: place
and size of every shape, every font size, every color. No diagram fell back to the block list, and no layout shows fewer
points or levels than Office's of that name. The few differences left are font sizes and places of single shapes.

`Fidelity smartart <deck>` compares the engine with the drawings in any presentation PowerPoint saved.
