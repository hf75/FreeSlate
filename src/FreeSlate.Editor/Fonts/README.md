# Fonts the editor brings

The editor's shelf (see `Writing/EngineFonts.cs`): families that come with the program, so that a document looks the same where
they are not installed, above all on a page, which sees no fonts of the system. The desktop reads them beside the program
(`Fonts/`), a page fetches a family's files (`fonts/`) only when a document needs them, and once it is up those of the two fonts
the engine asks for by itself, for equations and symbols (the twins of Cambria Math and Segoe UI Symbol).

## Metric twins of Office's fonts

Free families made to the widths of Office's fonts. Where a machine lacks the original, the engine lets its twin stand in for it
with the original's line metrics (`src/FreeSlate/Fonts/MetricTwins.cs`), so that lines and pages break where they do with the
original. The shelf has the twins of 191 Office families, every twin the engine knows that has files
(`src/FreeSlate/Fonts/MetricTwins.Table.cs`), in three groups by how they were checked.

They come from two projects, per family the one that came closer when both were laid out beside the originals:

- [open-metric-fonts](https://github.com/open-metric-fonts/open-metric-fonts), release 1.3.0 (commit `e8c44ab`, 2026-12-15)
- [Compatifont](https://github.com/compatifont/compatifont), commit `1f0a0e5` (2026-12-18)

The files are theirs unchanged, under their own names, each folder with the family's license (`OFL.txt`) and its history and
sources (`FONTLOG.txt`). Both projects draw their glyphs from open fonts (Arimo, Tinos, Carlito, Caladea, Gelasio, Open Sans,
Selawik, Lato, the Noto fonts, STIX and others) and take from the originals what makes text as wide and as high: advance
widths, kerning values, line metrics and, in Compatifont's, the tables of line heights and widths by size (VDMX, hdmx).

### Measured beside the original

The 96 families whose originals were at hand as font files (Windows 11's fonts and the cloud fonts Office had loaded): first
those of Office's default and theme fonts, of the document fonts every Windows brings and of the two fonts the engine itself
falls back to for symbols and Armenian (Segoe UI Symbol, Sylfaen), then the others by the original's name. Laid out with the
originals and with the twins alone, 379 of 385 documents and decks place every character alike; the others break their
lines alike (see `MetricTwins.cs`).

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

A twin comes with all its styles. Where only some of an original's styles were at hand (Arial Nova's regular, for one), the
twin's other styles keep their own line metrics.

### Measured beside a named instance

Bahnschrift's widths and weights and Sitka's sizes are named instances of their variable fonts, which Windows lists as families
of their own; open-metric-fonts has a static twin of each. Beside the instances (50 faces, 39,900 characters) the twins have
the original's line metrics and every advance but nine: those, all of Sitka Display Semibold (%, µ, ﬀ and the t of its italic),
are a unit of 2250 wider than the instance's as Windows rounds it. Of a document and a deck per family (96 files), 94 place
every character alike; the two documents in Sitka Display Semibold differ by up to 0.25 pt within a line.

| Family | Stands in for | Styles | From | License |
|---|---|---|---|---|
| Gleis Condensed (`Gleis/`) | Bahnschrift Condensed | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis Light (`Gleis/`) | Bahnschrift Light | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis Light Condensed (`Gleis/`) | Bahnschrift Light Condensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis Light SemiCondensed (`Gleis/`) | Bahnschrift Light SemiCondensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiBold (`Gleis/`) | Bahnschrift SemiBold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiBold Condensed (`Gleis/`) | Bahnschrift SemiBold Condensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiBold SemiCondensed (`Gleis/`) | Bahnschrift SemiBold SemiCondensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiCondensed (`Gleis/`) | Bahnschrift SemiCondensed | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiLight (`Gleis/`) | Bahnschrift SemiLight | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiLight Condensed (`Gleis/`) | Bahnschrift SemiLight Condensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Gleis SemiLight SemiCondensed (`Gleis/`) | Bahnschrift SemiLight SemiCondensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Banner (`Baranof/`) | Sitka Banner | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Banner Semibold (`Baranof/`) | Sitka Banner Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Display (`Baranof/`) | Sitka Display | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Display Semibold (`Baranof/`) | Sitka Display Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Heading (`Baranof/`) | Sitka Heading | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Heading Semibold (`Baranof/`) | Sitka Heading Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Small (`Baranof/`) | Sitka Small | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Small Semibold (`Baranof/`) | Sitka Small Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Subheading (`Baranof/`) | Sitka Subheading | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Subheading Semibold (`Baranof/`) | Sitka Subheading Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Baranof Text Semibold (`Baranof/`) | Sitka Text Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |

### Not measured

The 73 families whose originals were not at hand: Office's cloud fonts that Office had not loaded on the machine the others
were measured on (Bierstadt, Grandview, Seaford, Skeena, Tenorite, Georgia Pro, Rockwell Nova, Walbaum, further weights of
Aptos and others). They are open-metric-fonts' twins by the names that project gives them, not checked here. They keep their
own line metrics; in the 189 faces of the project that were measured, those were the original's, and so was every advance.

| Family | Stands in for | Styles | From | License |
|---|---|---|---|---|
| Dune (`Dune/`) | Abadi | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Faience (`Faience/`) | Amasis MT Pro | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Faience Black (`Faience/`) | Amasis MT Pro Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Faience Light (`Faience/`) | Amasis MT Pro Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Faience Medium (`Faience/`) | Amasis MT Pro Medium | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Sans Black (`MorrowSans/`) | Aptos Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Sans ExtraBold (`MorrowSans/`) | Aptos ExtraBold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Mono (`MorrowMono/`) | Aptos Mono | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Sans SemiBold (`MorrowSans/`) | Aptos SemiBold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Morrow Serif (`MorrowSerif/`) | Aptos Serif | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Aerie Nova Cond (`AerieNova/`) | Arial Nova Cond | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Aerie Nova Cond Light (`AerieNova/`) | Arial Nova Cond Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Onward Demi (`Onward/`) | Avenir Next LT Pro Demi | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Sawtooth (`Sawtooth/`) | Bierstadt | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Sawtooth Display (`Sawtooth/`) | Bierstadt Display | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Pitlane (`Pitlane/`) | Daytona | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Pitlane Condensed (`Pitlane/`) | Daytona Condensed | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Pitlane Condensed Light (`Pitlane/`) | Daytona Condensed Light | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Pitlane Light (`Pitlane/`) | Daytona Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree (`Peachtree/`) | Georgia Pro | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Black (`Peachtree/`) | Georgia Pro Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Cond (`Peachtree/`) | Georgia Pro Cond | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Cond Black (`Peachtree/`) | Georgia Pro Cond Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Cond Light (`Peachtree/`) | Georgia Pro Cond Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Cond Semibold (`Peachtree/`) | Georgia Pro Cond Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Light (`Peachtree/`) | Georgia Pro Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Peachtree Semibold (`Peachtree/`) | Georgia Pro Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova (`RillNova/`) | Gill Sans Nova | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova Cond (`RillNova/`) | Gill Sans Nova Cond | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova Cond Lt (`RillNova/`) | Gill Sans Nova Cond Lt | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova Cond Ultra Bold (`RillNova/`) | Gill Sans Nova Cond Ultra Bold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova Cond XBd (`RillNova/`) | Gill Sans Nova Cond XBd | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Rill Nova Ultra Bold (`RillNova/`) | Gill Sans Nova Ultra Bold | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Overlook (`Overlook/`) | Grandview | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Overlook Display (`Overlook/`) | Grandview Display | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Marquee (`Marquee/`) | Posterama | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Light (`Quarry/`) | Rockwell Light | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Nova (`QuarryNova/`) | Rockwell Nova | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Nova Cond (`QuarryNova/`) | Rockwell Nova Cond | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Nova Cond Light (`QuarryNova/`) | Rockwell Nova Cond Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Nova Extra Bold (`QuarryNova/`) | Rockwell Nova Extra Bold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Quarry Nova Light (`QuarryNova/`) | Rockwell Nova Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Tympan (`Tympan/`) | Sabon Next LT | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Calvi (`Calvi/`) | Sagona | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Calvi Book (`Calvi/`) | Sagona Book | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Calvi ExtraLight (`Calvi/`) | Sagona ExtraLight | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Tidewater (`Tidewater/`) | Seaford | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Tidewater Display (`Tidewater/`) | Seaford Display | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Stikine (`Stikine/`) | Skeena | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Stikine Display (`Stikine/`) | Skeena Display | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Cuprite (`Cuprite/`) | Tenorite | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Cuprite Display (`Cuprite/`) | Tenorite Display | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Wharf (`Wharf/`) | Trade Gothic Next | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Wharf Cond (`Wharf/`) | Trade Gothic Next Cond | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Wharf Heavy (`Wharf/`) | Trade Gothic Next Heavy | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Wharf HvyCd (`Wharf/`) | Trade Gothic Next HvyCd | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Wharf Light (`Wharf/`) | Trade Gothic Next Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Orbis Condensed (`Orbis/`) | Univers Condensed | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Orbis Condensed Light (`Orbis/`) | Univers Condensed Light | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Orbis Light (`Orbis/`) | Univers Light | 1 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Black (`GladePro/`) | Verdana Pro Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Cond (`GladePro/`) | Verdana Pro Cond | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Cond Black (`GladePro/`) | Verdana Pro Cond Black | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Cond Light (`GladePro/`) | Verdana Pro Cond Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Cond Semibold (`GladePro/`) | Verdana Pro Cond Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Light (`GladePro/`) | Verdana Pro Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Glade Pro Semibold (`GladePro/`) | Verdana Pro Semibold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Weimar Display (`Weimar/`) | Walbaum Display | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Weimar Display Heavy (`Weimar/`) | Walbaum Display Heavy | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Weimar Display Light (`Weimar/`) | Walbaum Display Light | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Weimar Display SemiBold (`Weimar/`) | Walbaum Display SemiBold | 2 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Weimar Heading (`Weimar/`) | Walbaum Heading | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |
| Weimar Text (`Weimar/`) | Walbaum Text | 4 | open-metric-fonts 1.3.0 | OFL 1.1 |

The engine knows two more names, Sitka and Walbaum, which no font file of the twins carries: the fonts are Sitka Text, Walbaum
Text and their siblings above.

## Other families

| Family | From | License |
|---|---|---|
| Roboto, Open Sans, Lato, Montserrat, Lora, Playfair Display | Google Fonts | OFL 1.1 |

Each in four static styles (Regular, Bold, Italic, BoldItalic), as Google Fonts' download gave them on 2026-11-07, with its
license beside them.
