# Fonts the editor brings

The editor's shelf (see `Writing/EngineFonts.cs`): families that come with the program, so that a document looks the same where
they are not installed, above all on a page, which sees no fonts of the system. The desktop reads them beside the program
(`Fonts/`), a page fetches a family's files (`fonts/`) only when a document needs them, and once it is up those of the two fonts
the engine asks for by itself, for equations and symbols (the twins of Cambria Math and Segoe UI Symbol).

## Metric twins of Office's fonts

Free families made to the widths of Office's fonts. Where a machine lacks the original, the engine lets its twin stand in for it
with the original's line metrics (`src/FreeSlate/Fonts/MetricTwins.cs`), so that lines and pages break where they do with the
original. The shelf has the twins of the 96 Office families whose originals were at hand to measure them: first those of
Office's default and theme fonts, of the document fonts every Windows brings and of the two fonts the engine itself falls back
to for symbols and Armenian (Segoe UI Symbol, Sylfaen), then the others by the original's name.

| Family | Stands in for | Styles | From | License |
|---|---|---|---|---|
| Morrow Sans (`MorrowSans/`) | Aptos | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Sans Display (`MorrowSans/`) | Aptos Display | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Celeborn CF (`CelebornCF/`) | Calibri | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Vernier Light (`Vernier/`) | Calibri Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Caladea CF (`CaladeaCF/`) | Cambria | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Caladea Math CF (`CaladeaMathCF/`) | Cambria Math | 1 | Compatifont 1f0a0e5 | OFL 1.1 |
| Arimo CF (`ArimoCF/`) | Arial | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Aerie Black (`AerieBlack/`) | Arial Black | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Arimo Narrow CF (`ArimoNarrowCF/`) | Arial Narrow | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Tinos CF (`TinosCF/`) | Times New Roman | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Curunír CF (`CurunirCF/`) | Courier New | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Gelasio CF (`GelasioCF/`) | Georgia | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Glade (`Glade/`) | Verdana | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Tamarack (`Tamarack/`) | Tahoma | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Mangonel (`Mangonel/`) | Trebuchet MS | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Casement (`Casement/`) | Segoe UI | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Balm Mono (`BalmMono/`) | Consolas | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Comic Relief CF (`ComicReliefCF/`) | Comic Sans MS | 4 | Compatifont 1f0a0e5 | OFL 1.1 |
| Anvil (`Anvil/`) | Impact | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Zenith (`Zenith/`) | Tw Cen MT | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Colines (`Colines/`) | Garamond | 3 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Compass (`Compass/`) | Century Gothic | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill (`Rill/`) | Gill Sans MT | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Leyden Book (`Leyden/`) | Franklin Gothic Book | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Leyden Medium (`Leyden/`) | Franklin Gothic Medium | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Lintel (`Lintel/`) | Corbel | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Fidela (`Fidela/`) | Constantia | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Hornbook (`Hornbook/`) | Century Schoolbook | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Taper (`Taper/`) | Candara | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry (`Quarry/`) | Rockwell | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Loggia (`Loggia/`) | Palatino Linotype | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Countersign (`Countersign/`) | Symbol | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Shearwater (`Shearwater/`) | Wingdings | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Shearwater 2 (`Shearwater2/`) | Wingdings 2 | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Shearwater 3 (`Shearwater3/`) | Wingdings 3 | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Skein (`Skein/`) | Webdings | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Casement Signs (`CasementSigns/`) | Segoe UI Symbol | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Plinth (`Plinth/`) | Sylfaen | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Sans Light (`MorrowSans/`) | Aptos Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Sans Narrow (`MorrowSans/`) | Aptos Narrow | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Aerie Nova (`AerieNova/`) | Arial Nova | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Aerie Nova Light (`AerieNova/`) | Arial Nova Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Onward (`Onward/`) | Avenir Next LT Pro | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Onward Light (`Onward/`) | Avenir Next LT Pro Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis (`Gleis/`) | Bahnschrift | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Easyhill (`Easyhill/`) | Baskerville Old Face | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Parma (`Parma/`) | Bodoni MT | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Parma Black (`Parma/`) | Bodoni MT Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Parma Condensed (`Parma/`) | Bodoni MT Condensed | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Parma Poster Compressed (`Parma/`) | Bodoni MT Poster Compressed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Vellum (`Vellum/`) | Book Antiqua | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Bindery (`Bindery/`) | Bookman Old Style | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Bancroft (`Bancroft/`) | Californian FB | 3 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Ursa (`Ursa/`) | Calisto MT | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Taper Light (`Taper/`) | Candara Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Almanac (`Almanac/`) | Century | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Lintel Light (`Lintel/`) | Corbel Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Leyden Demi (`Leyden/`) | Franklin Gothic Demi | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Leyden Demi Cond (`Leyden/`) | Franklin Gothic Demi Cond | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Leyden Heavy (`Leyden/`) | Franklin Gothic Heavy | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Leyden Medium Cond (`Leyden/`) | Franklin Gothic Medium Cond | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Seraphine (`Seraphine/`) | Gabriola | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Condensed (`Rill/`) | Gill Sans MT Condensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Ext Condensed Bold (`Rill/`) | Gill Sans MT Ext Condensed Bold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova Light (`RillNova/`) | Gill Sans Nova Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Ultra Bold (`Rill/`) | Gill Sans Ultra Bold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Ultra Bold Condensed (`Rill/`) | Gill Sans Ultra Bold Condensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Oakwood (`Oakwood/`) | Goudy Old Style | 3 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Scrawl (`Scrawl/`) | Ink Free | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Plumeria CF (`PlumeriaCF/`) | Leelawadee UI | 2 | Compatifont 1f0a0e5 | OFL 1.1 |
| Prism Bright (`Prism/`) | Lucida Bright | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Calligraphy (`Prism/`) | Lucida Calligraphy | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Console (`Prism/`) | Lucida Console | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Fax (`Prism/`) | Lucida Fax | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Handwriting (`Prism/`) | Lucida Handwriting | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Sans (`Prism/`) | Lucida Sans | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Sans Typewriter (`Prism/`) | Lucida Sans Typewriter | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Prism Sans Unicode (`Prism/`) | Lucida Sans Unicode | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Ordinal (`Ordinal/`) | Microsoft Sans Serif | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Lagoon (`Lagoon/`) | MV Boli | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rhine (`Rhine/`) | Neue Haas Grotesk Text Pro | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Ditchling (`Ditchling/`) | Perpetua | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Ditchling Titling MT (`Ditchling/`) | Perpetua Titling MT | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Condensed (`Quarry/`) | Rockwell Condensed | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Extra Bold (`Quarry/`) | Rockwell Extra Bold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Penmark (`Penmark/`) | Segoe Print | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Flourish (`Flourish/`) | Segoe Script | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Casement Black (`Casement/`) | Segoe UI Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Casement Light (`Casement/`) | Segoe UI Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Casement Semibold (`Casement/`) | Segoe UI Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Casement Semilight (`Casement/`) | Segoe UI Semilight | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Text (`Baranof/`) | Sitka Text | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Zenith Condensed (`Zenith/`) | Tw Cen MT Condensed | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Zenith Condensed Extra Bold (`Zenith/`) | Tw Cen MT Condensed Extra Bold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Orbis (`Orbis/`) | Univers | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro (`GladePro/`) | Verdana Pro | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |

They come from two projects, per family the one that came closer when both were laid out beside the originals:

- [open-metric-fonts](https://github.com/open-metric-fonts/open-metric-fonts), release 1.3.0 (commit `e8c44ab`, 2026-12-15)
- [Compatifont](https://github.com/compatifont/compatifont), commit `1f0a0e5` (2026-12-18)

The files are theirs unchanged, under their own names, each folder with the family's license (`OFL.txt`) and its history and
sources (`FONTLOG.txt`). Both projects draw their glyphs from open fonts (Arimo, Tinos, Carlito, Caladea, Gelasio, Open Sans,
Selawik, Lato, the Noto fonts, STIX and others) and take from the originals what makes text as wide and as high: advance
widths, kerning values, line metrics and, in Compatifont's, the tables of line heights and widths by size (VDMX, hdmx).

A twin comes with all its styles. Where only some of an original's styles were at hand (Arial Nova's regular, for one), the
twin's other styles keep their own line metrics.

The engine knows the twins of 193 Office families (`src/FreeSlate/Fonts/MetricTwins.Table.cs`). The 97 that are not on this
shelf are those whose originals were not at hand: Office's cloud fonts that were not loaded (further weights of Aptos, Georgia
Pro, Seaford, Tenorite, Walbaum and others) and the named widths, weights and sizes of Bahnschrift and Sitka. open-metric-fonts
names their twins, which keep their own line metrics; a system that has those twins installed uses them. To put one on the
shelf, copy its folder here and give it a row in `EngineFonts.Families`.

## Other families

| Family | From | License |
|---|---|---|
| Roboto, Open Sans, Lato, Montserrat, Lora, Playfair Display | Google Fonts | OFL 1.1 |

Each in four static styles (Regular, Bold, Italic, BoldItalic), as Google Fonts' download gave them on 2026-11-07, with its
license beside them.
