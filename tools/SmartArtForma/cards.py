"""Cards of text: a title and what there is to say about it."""
from registry import recipe
from flows import *


def cards(s, ratio, gap=.12, most=None, **options):
    """Cards side by side, all of one size."""
    flow = row(s, ratio=ratio, gap=gap, **options)
    return flow, flow.card(canvas=True)


@recipe("HorizontalActionList")
def heads(s):
    begin(s); sizes(s, "title", "lone", "body<title*.9")
    flow, card = cards(s, 1.1, .06)
    card.place("title", (0, 0, 1, .28)); card.place("body", (0, .29, 1, .71)); card.place("lone", (0, .34, 1, .32))
    some, none = card.kids()
    some.words("title", "node1", None, "self", "rect")
    some.words("body", "bgAccFollowNode1", None, "kids", "rect", align="l", anchor="t")
    none.words("lone", "node1", None, "self", "rect")
    flow.close()


@recipe("NumberedTitleCardList")
def numbered_cards(s):
    begin(s); sizes(s, "number", "title", "body<title*.8")
    flow, card = cards(s, 1.2, .07)
    card.mark("frame", "bgAccFollowNode1", FULL, *LEAF)
    card.words("number", "node1", (.06, .05, .3, .17), "link", "rect", margin=.05)
    card.words("title", "revTx", (.03, .26, .94, .2), "self", align="l", margin=.2)
    card.words("body", "revTx", (.03, .46, .94, .5), "kids", align="l", anchor="t", bullets=2, margin=.25)
    flow.close()


@recipe("NumberedTitleList")
def numbered_titles(s):
    begin(s); sizes(s, "number", "title", "body<title*.8")
    flow, card = cards(s, 1.25, .08)
    card.mark("frame", "bgAccFollowNode1", (0, .14, 1, .86), *SOFT)
    card.place("number", "cx = .5 w, t = 0, w = .28 h, h = .28 h")
    card.words("number", "node1", None, "link", "ellipse", margin=.05)
    card.words("title", "revTx", (.04, .3, .92, .18), "self", margin=.1)
    card.words("body", "revTx", (.04, .5, .92, .47), "kids", align="ctr", anchor="t", bullets=2, margin=.1)
    flow.close()


@recipe("TextCardShortLine", "TextCardShortLineNumber")
def short_rules(s, key):
    numbered = key.endswith("Number")
    begin(s); sizes(s, "title", "body<title*.8")
    if numbered:
        s.let("*number.font == 65")
    flow, card = cards(s, 1.05, .14)
    card.mark("rule", "node1", (.02, 0, .22, .03), "rect")
    top = .24 if numbered else .06
    if numbered:
        card.words("number", "revTx", (0, .05, 1, .2), "link", align="l", margin=.1)
    card.words("title", "revTx", (0, top, 1, .22), "self", align="l", margin=.1)
    card.words("body", "revTx", (0, top + .23, 1, .77 - top), "kids", align="l", anchor="t", bullets=2, margin=.1)
    flow.close()


@recipe("TextCardShortLineQuote")
def quotes(s):
    """The subpoint is what was said, the point who said it."""
    begin(s); sizes(s, "quote", "source<quote*.7", "lone")
    flow, card = cards(s, .8, .14)
    card.mark("rule", "node1", (.02, 0, .16, .035), "rect")
    card.place("quote", (0, .07, 1, .7)); card.place("source", (0, .79, 1, .2)); card.place("lone", (0, .07, 1, .3))
    some, none = card.kids()
    some.words("quote", "revTx", None, "kids", align="l", anchor="t", bullets=2, margin=.1)
    some.words("source", "revTx", None, "self", align="l", margin=.1)
    none.words("lone", "revTx", None, "self", align="l", anchor="t", margin=.1)
    flow.close()


@recipe("TextCardShortLineWide")
def wide_rows(s):
    begin(s); sizes(s, "title", "lone", "body<title*.85")
    flow = column(s, height=.26, gap=.16)
    card = flow.card(canvas=True)
    card.mark("rule", "node1", (0, 0, .09, .05), "rect")
    card.place("title", (0, .08, .34, .92)); card.place("body", (.38, .08, .62, .92)); card.place("lone", (0, .08, 1, .92))
    some, none = card.kids()
    some.words("title", "revTx", None, "self", align="l", anchor="t", margin=.1)
    some.words("body", "revTx", None, "kids", align="l", anchor="t", bullets=2, margin=.1)
    none.words("lone", "revTx", None, "self", align="l", anchor="t", margin=.1)
    flow.close()


@recipe("TextCardSideLineIcon", "TextCardSideLineNumbered")
def side_rules(s, key):
    numbered = key.endswith("Numbered")
    begin(s); sizes(s, "title", "body<title*.8")
    if numbered:
        s.let("*number.font == 65")
    flow, card = cards(s, 1.05, .12)
    card.mark("rule", "node1", (0, 0, .025, 1), "rect")
    if numbered:
        card.words("number", "revTx", (.07, 0, .93, .24), "link", align="l", margin=.1)
    else:
        card.place("photo", "l = .09 w, t = .02 h, w = .2 h, h = .2 h")
        card.photo("photo", None, "rect", label="alignNode1")
    card.words("title", "revTx", (.07, .27, .93, .22), "self", align="l", margin=.1)
    card.words("body", "revTx", (.07, .5, .93, .5), "kids", align="l", anchor="t", bullets=2, margin=.1)
    flow.close()


@recipe("TextCardSideLineQuote")
def side_quotes(s):
    begin(s); sizes(s, "quote", "source<quote*.7", "lone")
    flow, card = cards(s, .8, .14)
    card.mark("rule", "node1", (0, 0, .025, 1), "rect")
    card.place("quote", (.06, 0, .94, .76)); card.place("source", (.06, .78, .94, .22)); card.place("lone", (.06, 0, .94, 1))
    some, none = card.kids()
    some.words("quote", "revTx", None, "kids", align="l", anchor="t", bullets=2, margin=.1)
    some.words("source", "revTx", None, "self", align="l", margin=.1)
    none.words("lone", "revTx", None, "self", align="l", margin=.1)
    flow.close()


@recipe("TextCardSideLineWideImage")
def side_photos(s):
    begin(s); sizes(s, "title", "body<title*.8")
    flow = column(s, height=.4, gap=.1)
    card = flow.card(canvas=True)
    card.mark("rule", "node1", (0, 0, .008, 1), "rect")
    card.words("title", "revTx", (.025, 0, .4, .4), "self", align="l", anchor="b", margin=.1)
    card.words("body", "revTx", (.025, .42, .4, .58), "kids", align="l", anchor="t", bullets=2, margin=.1)
    card.photo("photo", (.46, 0, .54, 1), "rect")
    flow.close()
