"""What every layout says: key | sample | German title | English title | German description | English description.

The key is the last part of the id Office's own layout of the same meaning has, so that a program can offer either. The
sample tells which points a new diagram begins with and the preview shows, as many as with Office's own layout: "3" three
points, "3x2" three points with two subpoints each, "2,0" two points of which only the first has subpoints, "tree" a tree.
"""

LAYOUTS = """
default|5|Kacheln|Tiles|Gleichrangige Punkte ohne Reihenfolge. Unterpunkte stehen in der Kachel.|Points of equal rank in no order. Subpoints stand inside the tile.
list1|3|Kästen mit Reiter|Boxes with a tab|Der Titel sitzt als Reiter auf dem Rahmen, die Unterpunkte stehen im Kasten darunter.|The title sits on the frame like a tab, with its subpoints in the box below.
vList2|2x1|Titelbalken|Title bars|Balken über die ganze Breite, die Unterpunkte als Aufzählung darunter. Für längere Texte.|Bars across the full width with the subpoints as bullets below. For longer texts.
vList5|3x2|Zeilen mit Stichwort|Rows with a keyword|Links das Stichwort, rechts daneben seine Unterpunkte.|A keyword on the left, its subpoints beside it.
vList6|2x2|Stichwort und Folge|Keyword and consequence|Links der Punkt, rechts ein Pfeil mit dem, was daraus folgt.|A point on the left and an arrow with what follows from it.
vList3|3|Balken mit Porträt|Bars with a portrait|Vor jedem Balken sitzt ein rundes Bild.|A round picture sits in front of every bar.
vList4|3x2|Balken mit Bildfeld|Bars with a picture field|Jeder Balken trägt links ein Bild, daneben Titel und Unterpunkte.|Every bar carries a picture on its left with title and subpoints beside it.
hList1|3x2|Spalten mit Kopf|Columns with a head|Über jeder Spalte steht der Punkt, in der Spalte stehen die Unterpunkte.|The point heads the column, its subpoints fill it.
hList2|3x2|Spalten mit Seitentitel|Columns with a side title|Der Titel läuft senkrecht neben den Unterpunkten, darüber sitzt ein kleines Bild.|The title runs upward beside the subpoints, with a small picture above it.
hList3|1x3|Dach und Säulen|Roof and pillars|Der erste Punkt spannt sich als Dach über seine Unterpunkte.|The first point spans its subpoints like a roof.
hList6|3x2|Trapeze nebeneinander|Trapezoids side by side|Trapeze mit Titel und Unterpunkten, für Themen, die zusammengehören.|Trapezoids with title and subpoints, for topics that belong together.
hList7|3|Bilder mit Verbindung|Pictures with a bond|Spalten mit rundem Bild, ein Doppelpfeil verbindet alle.|Columns with a round picture, held together by one arrow with two heads.
hList9|2x2|Runder Titel am Stapel|Round title at a stack|Ein runder Titel sitzt an der Ecke eines Stapels aus Unterpunkten.|A round title sits at the corner of a stack of subpoints.
bList2|3|Karten mit Titelfuß|Cards with a title foot|Oben die Unterpunkte, unten der Titel, an der Ecke ein rundes Bild.|Subpoints above, the title at the foot and a round picture at the corner.
lProcess2|3x2|Gruppen in Bändern|Groups in bands|Jeder Punkt ist ein Band mit Titel, die Unterpunkte sind Karten darin.|Every point is a band with a title, its subpoints are cards inside.
BlockDescendingList|3x2|Absteigende Säulen|Descending pillars|Säulen, die von links nach rechts niedriger werden. Bis zu sieben Punkte.|Pillars that get lower from left to right. Up to seven points.
AlternatingHexagons|3x1|Waben im Wechsel|Alternating honeycombs|Der Titel steht in einer Wabe, der Text abwechselnd rechts und links davon.|The title stands in a hexagon, its text right and left of it in turn.
IconCircleLabelList|3|Symbole mit Beschriftung|Labelled symbols|Ein Symbol im Ring mit einer kurzen Beschriftung darunter. Unterpunkte bleiben verborgen.|A symbol in a ring with a short label below. Subpoints stay hidden.
HorizontalActionList|3x1|Handlungsfelder nebeneinander|Fields of action in a row|Farbiger Kopf, darunter die Schritte im Rahmen.|A colored head with the actions in a frame below.
VerticalActionList|5x1|Handlungsfelder untereinander|Fields of action in rows|Links der farbige Titel, rechts die Schritte im Rahmen.|A colored title on the left, the actions in a frame on the right.
SquareAccentList|2x3|Titel mit Merkpunkten|Title with check squares|Titel über einem Balken, vor jedem Unterpunkt ein kleines Quadrat.|A title above a bar and a small square before every subpoint.
VerticalAccentList|3x1|Text mit laufenden Marken|Text with moving marks|Unter jedem Titel laufen schräge Marken nach rechts, darunter stehen die Unterpunkte.|Slanted marks move to the right under every title, with the subpoints in a box below.
VerticalCircleList|2x2|Kreise am Rand|Circles at the margin|Große Kreise vor den Punkten, kleine vor den Unterpunkten.|Large circles before the points, small ones before the subpoints.
VerticalCurvedList|3|Zeilen am Bogen|Rows along an arc|Balken, deren Kreise einem Bogen folgen. Bis zu sieben Punkte.|Bars whose circles follow an arc. Up to seven points.
LinedList|1x3|Verzeichnis mit Linien|Directory with rules|Links das Thema, rechts die Einträge, getrennt durch Linien.|A topic on the left, its entries on the right, parted by rules.
IncreasingCircleProcess|3x1|Kreise, die sich füllen|Circles that fill up|Kreise füllen sich Schritt für Schritt. Bis zu sieben Punkte.|Circles fill up step by step. Up to seven points.
PieProcess|3x1|Wachsende Anteile|Growing shares|Ein Kreisstück wächst mit jedem Schritt bis zum ganzen Kreis. Bis zu sieben Punkte.|A slice grows with every step into the whole circle. Up to seven points.
PictureStrips|3|Streifen mit Bild|Strips with a picture|Schmale Karten, an deren Ecke ein Bild sitzt.|Narrow cards with a picture at their corner.
NumberedTitleCardList|3|Karten mit großer Ziffer|Cards with a large number|Oben die Nummer, darunter Titel und Text.|The number on top, title and text below.
NumberedTitleList|3|Karten mit Nummernsiegel|Cards with a number seal|Die Nummer im Kreis, darunter Titel und Text auf einer Karte.|The number in a circle, title and text on a card below.
TextCardShortLine|3x1|Strich, Titel, Text|Rule, title, text|Ein kurzer Strich über jedem Titel, darunter der Text.|A short rule above every title and the text below.
TextCardShortLineNumber|3x1|Strich und Nummer|Rule and number|Kurzer Strich, Nummer, Titel und Text untereinander.|A short rule, a number, title and text one below the other.
TextCardShortLineQuote|3x1|Zitat über dem Strich|Quote above a rule|Das Zitat steht als Unterpunkt, die Quelle ist der Punkt.|The quote is the subpoint, its source the point.
TextCardShortLineWide|3x1|Breite Zeilen mit Strich|Wide rows with a rule|Titel links, Text rechts, über jeder Zeile ein kurzer Strich.|Title on the left, text on the right and a short rule above every row.
TextCardSideLineIcon|3x1|Seitenstrich und Symbol|Side rule and symbol|Neben dem Strich stehen Symbol, Titel und Text.|A symbol, title and text stand beside a rule.
TextCardSideLineNumbered|3x1|Seitenstrich und Nummer|Side rule and number|Neben dem Strich stehen Nummer, Titel und Text.|A number, title and text stand beside a rule.
TextCardSideLineQuote|3x1|Zitat am Seitenstrich|Quote at a side rule|Das Zitat steht als Unterpunkt, die Quelle ist der Punkt.|The quote is the subpoint, its source the point.
TextCardSideLineWideImage|3x1|Zeilen mit breitem Bild|Rows with a wide picture|Links Strich, Titel und Text, rechts ein breites Bild.|A rule, title and text on the left and a wide picture on the right.
process1|3|Klare Folge|Clear sequence|Schritte von links nach rechts mit Pfeilen dazwischen.|Steps from left to right with arrows in between.
process2|3|Von oben nach unten|From top to bottom|Schritte untereinander mit Pfeilen dazwischen.|Steps one below the other with arrows in between.
process3|3x1|Schritt und Ergebnis|Step and result|Hinter jedem Schritt liegt eine Karte mit seinen Unterpunkten.|A card with its subpoints lies under every step.
process4|3x2|Etappen mit Feldern|Stages with cells|Etappen untereinander, ihre Unterpunkte stehen als Felder darunter.|Stages one below the other with their subpoints as cells beneath.
process5|5|Hin und zurück|There and back|Viele Schritte in Zeilen, die abwechselnd nach rechts und links laufen.|Many steps in rows that run right and left in turn.
bProcess2|9|Runde Stationen|Round stations|Start und Ziel sind große Kreise, die Schritte dazwischen kleinere.|Start and finish are large circles, the steps between them smaller ones.
bProcess3|5|Zeile für Zeile|Row by row|Viele Schritte, jede Zeile beginnt wieder links.|Many steps, every row starts on the left again.
bProcess4|9|Spalte für Spalte|Column by column|Die Schritte laufen in Spalten hinab und wieder hinauf, verbunden durch Balken.|The steps run down and up again in columns, joined by bars.
chevron1|3|Pfeilspitzen|Arrowheads|Pfeilspitzen in einer Reihe, die Unterpunkte darunter.|Arrowheads in a row with the subpoints below.
chevron2|3x2|Pfeile nach unten|Arrows downward|Links Pfeile nach unten, rechts daneben die Unterpunkte.|Arrows pointing down on the left, the subpoints beside them.
hChevron3|3|Geschlossene Kette|Closed chain|Pfeilspitzen dicht an dicht, aller Text steht darin.|Arrowheads close together with all the text inside.
hProcess3|3|Ein großer Pfeil|One large arrow|Ein Pfeil trägt alle Schritte, die Unterpunkte stehen darunter.|One arrow carries all steps, their subpoints stand below.
hProcess4|3x2|Karten im Wechsel|Cards in turn|Titel abwechselnd unten und oben an der Karte, Bögen führen weiter.|Titles below and above the cards in turn, with arcs leading on.
hProcess6|3x2|Runde Titel auf Pfeilen|Round titles on arrows|Jeder Schritt ist ein Pfeil mit Unterpunkten und rundem Titel.|Every step is an arrow with its subpoints and a round title.
hProcess7|3x1|Blöcke mit Seitentitel|Blocks with a side title|Der Titel läuft senkrecht neben den Unterpunkten, kleine Dreiecke führen weiter.|The title runs upward beside the subpoints, small triangles lead on.
hProcess9|3|Horizont|Horizon|Karten vor einem großen Pfeil.|Cards in front of one large arrow.
hProcess10|3x2|Bilder im Ablauf|Pictures in sequence|Zu jedem Schritt ein Bild, darüber eine Karte mit Text.|A picture for every step with a card of text upon it.
hProcess11|3|Zeitband|Band of time|Ereignisse über und unter einem Pfeil, jedes mit einem Punkt.|Events above and below an arrow, each marked by a dot.
lProcess1|2x2|Teilabläufe|Partial sequences|Jeder Punkt führt senkrecht über seine Unterpunkte weiter.|Every point leads downward through its subpoints.
lProcess3|3x2|Reihen aus Pfeilspitzen|Rows of arrowheads|Jede Zeile beginnt mit dem Punkt und läuft über seine Unterpunkte.|Every row starts with the point and runs through its subpoints.
vProcess5|3|Versetzte Stufen|Staggered steps|Breite Karten rücken Stufe für Stufe nach rechts.|Wide cards move to the right step by step.
arrow2|3|Steigender Kurs|Rising course|Punkte auf einem steigenden Pfeil werden größer. Bis zu fünf Punkte.|Dots on a rising arrow get larger. Up to five points.
DescendingProcess|5|Fallender Kurs|Falling course|Punkte entlang eines fallenden Pfeils. Bis zu sieben Punkte.|Points along a falling arrow. Up to seven points.
StepUpProcess|3|Treppe hinauf|Stairs up|Jede Stufe liegt höher als die vorige.|Every step lies higher than the one before.
StepDownProcess|3x1|Treppe hinab|Stairs down|Stufen nach unten mit Pfeilen, die Unterpunkte daneben.|Steps leading down with arrows, the subpoints beside them.
IncreasingArrowsProcess|3x1|Pfeile, die später beginnen|Arrows that start later|Jeder Pfeil beginnt ein Stück später, darunter die Unterpunkte. Bis zu fünf Punkte.|Every arrow starts a little later, with the subpoints below. Up to five points.
CircleArrowProcess|3|Runde Pfeile|Round arrows|Offene Pfeilringe greifen ineinander, der letzte schließt den Ablauf. Bis zu sieben Punkte.|Open rings of arrows lead into one another and the last one ends the sequence. Up to seven points.
SubStepProcess|2,0,0|Etappen und Zwischenschritte|Stages and steps between|Zwischen großen Kreisen stehen die Unterpunkte als kleine Schritte. Bis zu sieben Punkte.|The subpoints stand as small steps between large circles. Up to seven points.
PhasedProcess|3,2,1|Vom Einzelnen zum Ganzen|From parts to a whole|Einzelne Kreise rücken zusammen und werden einer. Bis zu drei Phasen.|Single circles move together and become one. Up to three phases.
RandomtoResultProcess|2x1|Vom Versuch zum Ergebnis|From trial to result|Aus vielen Punkten wird über Zwischenschritte ein klares Ergebnis.|Many dots become one clear result by way of the steps between.
AscendingPictureAccentProcess|2|Aufstieg mit Bildern|Ascent with pictures|Runde Bilder steigen an, neben jedem ein Balken mit Titel. Bis zu sieben Punkte.|Round pictures climb, each with a title bar beside it. Up to seven points.
NumberedLinearArrowProcess|3|Nummern auf dem Weg|Numbers on the way|Nummern auf einem Pfeil, darunter die Karten.|Numbers on an arrow with the cards below.
BulletTimeline|5x1|Meilensteine an Stielen|Milestones on stems|Punkte auf der Achse, Texte abwechselnd darüber und darunter.|Dots on the axis with texts above and below in turn.
BulletTimelineInverted|5x1|Meilensteine mit Köpfen|Milestones with heads|Punkte am Ende der Stiele, Texte abwechselnd darüber und darunter.|Dots at the end of the stems with texts above and below in turn.
CircleAccentTimeline|2x2|Ringe und Ereignisse|Rings and events|Ein Ring für jeden Abschnitt, kleine Punkte für die Ereignisse darin.|A ring for every period and small dots for the events in it.
AlternatingCircleProcess|5x1|Kreiskette|Chain of circles|Große Kreise berühren sich, die Texte stehen abwechselnd darüber und darunter.|Large circles touch, with the texts above and below in turn.
NumberedDotsHorizontal|5x1|Etappen mit Ziffern|Numbered stages|Nummern auf einer Linie von links nach rechts, mit Titel und Text.|Numbers on a line from left to right with title and text.
NumberedDotsVertical|5x1|Etappen am Rand|Stages at the margin|Nummern auf einer Linie von oben nach unten, daneben Titel und Text.|Numbers on a line from top to bottom with title and text beside.
SmallDotsHorizontal|4x1|Punktfolge|Sequence of dots|Kleine Punkte auf einer Linie, oben der Zeitpunkt, unten der Text.|Small dots on a line with the date above and the text below.
SmallDotsVertical|4x1|Punktleiste|Bar of dots|Kleine Punkte auf einer senkrechten Linie, links der Zeitpunkt, rechts der Text.|Small dots on an upright line with the date on the left and the text on the right.
cycle1|5|Worte im Umlauf|Words in a round|Texte ohne Karten, dazwischen laufen Pfeilbögen.|Texts without cards and curved arrows running between them.
cycle2|5|Stationen im Kreis|Stations in a circle|Runde Stationen, Pfeile führen von einer zur nächsten.|Round stations with arrows leading from one to the next.
cycle3|5|Rundlauf|Round trip|Karten auf einem durchgehenden Pfeilring.|Cards on one unbroken ring of arrow.
cycle4|4x1|Vier Seiten einer Sache|Four sides of one thing|Vier Viertel, die sich ergänzen, die Unterpunkte in den Ecken.|Four quarters that complete one another with the subpoints in the corners.
cycle5|5|Kreislauf der Karten|Circuit of cards|Karten im Kreis, dünne Bögen zeigen die Richtung.|Cards in a circle with thin arcs showing the direction.
cycle6|5|Runde ohne Richtung|Round without direction|Karten im Kreis, verbunden durch dünne Bögen.|Cards in a circle joined by thin arcs.
cycle7|3|Wechselspiel|Interplay|Doppelpfeile verbinden die Karten in beide Richtungen.|Arrows with two heads join the cards in both directions.
cycle8|3|Umlauf in Segmenten|Round in segments|Kreisstücke mit Pfeilen entlang des Rands. Bis zu sieben Punkte.|Slices with arrows along their edge. Up to seven points.
radial6|1x4|Kern im Ring|Core in a ring|Der erste Punkt steht in der Mitte, seine Unterpunkte bilden den Ring.|The first point stands in the middle, its subpoints form the ring.
radial1|1x4|Nabe und Speichen|Hub and spokes|Der erste Punkt steht in der Mitte, Linien führen zu seinen Unterpunkten.|The first point stands in the middle with lines to its subpoints.
radial2|3x2|Bild mit Ausstrahlung|Picture with rays|Links ein großes Bild, die Punkte auf einem Bogen, daneben die Unterpunkte.|A large picture on the left, the points on an arc and their subpoints beside them.
radial3|1x4|Gemeinsamer Kern|Common core|Die Unterpunkte überlagern den ersten Punkt in der Mitte.|The subpoints overlap the first point in the middle.
radial4|1x3|Alles führt zur Mitte|Everything leads to the middle|Pfeile führen von den Unterpunkten zum ersten Punkt.|Arrows lead from the subpoints to the first point.
radial5|1x4|Von der Mitte aus|Out of the middle|Pfeile führen vom ersten Punkt zu seinen Unterpunkten.|Arrows lead from the first point to its subpoints.
RadialCluster|1x3|Thema mit Umfeld|Topic and surroundings|Quadrate um ein Thema, verbunden durch Linien.|Squares around a topic, joined to it by lines.
CircleRelationship|1x2|Großer Kreis, kleine Kreise|Large circle, small circles|Der erste Punkt ist der große Kreis, seine Unterpunkte sitzen an dessen Rand.|The first point is the large circle, its subpoints sit at its edge.
arrow1|2|Auseinander|Apart|Pfeile zeigen von der Mitte nach außen.|Arrows point outward from the middle.
arrow5|2|Zueinander|Together|Pfeile zeigen von außen zur Mitte.|Arrows point inward to the middle.
arrow3|2|Gewicht und Gegengewicht|Weight and counterweight|Was das eine hebt, senkt das andere. Bis zu zwei Punkte.|What raises one lowers the other. Up to two points.
arrow4|2|Auf und ab|Up and down|Zwei gegenläufige Entwicklungen. Bis zu zwei Punkte.|Two opposite developments. Up to two points.
arrow6|2|Ein Band, zwei Richtungen|One band, two directions|Ein Band mit zwei Spitzen für zwei Seiten einer Sache. Bis zu zwei Punkte.|A band with two heads for two sides of one thing. Up to two points.
balance1|2,3|Waage|Scales|Die Unterpunkte liegen als Gewichte auf der Waage, sie neigt sich zur schwereren Seite. Bis zu zwei Punkte.|The subpoints are weights on the scales, which tilt to the heavier side. Up to two points.
OpposingIdeas|2x1|Zwei Standpunkte|Two points of view|Ein geteiltes Feld, an den Seiten Pfeile in entgegengesetzte Richtungen. Bis zu zwei Punkte.|One divided field with arrows in opposite directions at its sides. Up to two points.
PlusandMinus|2|Dafür und dagegen|For and against|Links, was dafür spricht, rechts, was dagegen spricht. Bis zu zwei Punkte.|What speaks for it on the left, what speaks against it on the right. Up to two points.
ReverseList|2|Plätze tauschen|Changing places|Zwei Karten, die ihre Plätze tauschen. Bis zu zwei Punkte.|Two cards that change places. Up to two points.
equation1|3|Summe|Sum|Die Punkte ergeben zusammen den letzten.|The points add up to the last one.
equation2|3|Summe mit großem Ergebnis|Sum with a large result|Die Teile stehen untereinander, ein Pfeil führt zum großen Ergebnis.|The parts stand one below the other and an arrow leads to the large result.
funnel1|4|Auswahltrichter|Sieve|Die ersten Punkte kommen in den Trichter, der letzte kommt heraus. Bis zu vier Punkte.|The first points go in and the last one comes out. Up to four points.
gear1|3|Ineinander greifen|Meshing wheels|Zahnräder, die einander antreiben. Bis zu drei Punkte.|Toothed wheels that drive one another. Up to three points.
venn1|3|Gemeinsame Mitte|Common ground|Kreise, die sich überschneiden. Bis zu sieben Punkte.|Circles that overlap. Up to seven points.
venn2|4|Kreise im Kreis|Circles in circles|Jeder Kreis enthält die folgenden. Bis zu sieben Punkte.|Every circle contains the ones after it. Up to seven points.
venn3|4|Überlappende Reihe|Overlapping row|Kreise in einer Reihe, die sich mit ihren Nachbarn überschneiden.|Circles in a row that overlap with their neighbours.
target1|3|Ringe um das Ziel|Rings around the goal|Der erste Punkt ist die Mitte, die weiteren sind die Ringe darum. Bis zu fünf Punkte.|The first point is the middle, the others are the rings around it. Up to five points.
target2|3x2|Rahmen im Rahmen|Frames in frames|Jeder Rahmen enthält die folgenden, darin stehen seine Unterpunkte. Bis zu drei Punkte.|Every frame contains the ones after it and holds its subpoints. Up to three points.
target3|3x2|Halbe Ringe mit Zeilen|Half rings with rows|Zu jedem Ring gehört eine Zeile mit Titel und Unterpunkten. Bis zu sieben Punkte.|A row with title and subpoints belongs to every ring. Up to seven points.
chart3|3|Kreis aus Stücken|Circle of slices|Gleich große Stücke, das erste ist herausgezogen. Bis zu sieben Punkte.|Slices of equal size with the first one pulled out. Up to seven points.
matrix1|1x4|Vier Felder, ein Thema|Four fields, one topic|Der erste Punkt steht in der Mitte, seine Unterpunkte sind die vier Felder.|The first point stands in the middle, its subpoints are the four fields.
matrix2|4|Achsenkreuz|Crossing axes|Vier Karten zwischen zwei Achsen. Bis zu vier Punkte.|Four cards between two axes. Up to four points.
matrix3|4|Raute mit vier Feldern|Diamond with four fields|Vier Karten auf einer Raute. Bis zu vier Punkte.|Four cards on a diamond. Up to four points.
pyramid1|3|Schichten|Layers|Schichten von der Spitze bis zum Fundament, die Unterpunkte daneben.|Layers from the tip to the base with the subpoints beside them.
pyramid2|3|Karten vor der Pyramide|Cards before the pyramid|Karten untereinander vor einem Dreieck.|Cards one below the other in front of a triangle.
pyramid3|3|Auf der Spitze|Standing on its tip|Schichten, die nach unten schmaler werden, die Unterpunkte daneben.|Layers that get narrower downward with the subpoints beside them.
pyramid4|4|Dreieck aus Dreiecken|Triangle of triangles|Kleine Dreiecke bilden zusammen ein großes.|Small triangles form a large one.
orgChart1|org|Stellenplan|Reporting lines|Wer an wen berichtet, mit Assistenz und wählbarer Anordnung der Zweige.|Who reports to whom, with assistants and a choice of how branches hang.
NameandTitleOrganizationalChart|org|Stellenplan mit Funktion|Reporting lines with roles|Jede Stelle hat ein eigenes Feld für ihre Funktion.|Every position has a field of its own for the role.
HalfCircleOrganizationChart|org|Stellenplan mit Bögen|Reporting lines with arcs|Namen zwischen zwei Bögen, verbunden durch Linien.|Names between two arcs, joined by lines.
hierarchy1|tree|Stammbaum|Family tree|Ebenen von oben nach unten mit doppelten Karten.|Levels from top to bottom with doubled cards.
hierarchy2|tree|Verzweigung nach rechts|Branching to the right|Ebenen von links nach rechts mit geraden Linien.|Levels from left to right with straight lines.
hierarchy3|2x2|Kopf mit angehängten Karten|Head with hanging cards|Unter jedem Kopf hängen eingerückt seine Unterpunkte.|The subpoints hang indented below every head.
hierarchy4|tree|Tafel der Ebenen|Table of levels|Jede Karte ist so breit wie alles, was unter ihr steht.|Every card is as wide as all that stands below it.
hierarchy5|bands|Baum über Spalten|Tree over columns|Der erste Punkt ist der Baum, die weiteren beschriften seine Ebenen als Spalten.|The first point is the tree, the others label its levels as columns.
hierarchy6|bands|Baum über Zeilen|Tree over rows|Der erste Punkt ist der Baum, die weiteren beschriften seine Ebenen als Zeilen.|The first point is the tree, the others label its levels as rows.
HorizontalMultiLevelHierarchy|1x3|Baum am Rand|Tree at the margin|Links steht der Ursprung senkrecht, rechts folgen die Ebenen.|The origin stands upright on the left, the levels follow to the right.
HorizontalOrganizationChart|org|Stellenplan nach rechts|Reporting lines to the right|Wer an wen berichtet, von links nach rechts.|Who reports to whom from left to right.
CirclePictureHierarchy|tree|Stammbaum mit Porträts|Family tree with portraits|Runde Bilder mit Text daneben in Ebenen von oben nach unten.|Round pictures with text beside them in levels from top to bottom.
MeetTheTeam|4x1|Das sind wir|This is us|Rundes Bild, Name und Aufgabe.|A round picture, a name and a role.
MeetTheTeamCard|4x1|Namensschilder|Name plates|Längliche Karten mit rundem Bild, Name und Aufgabe.|Long cards with a round picture, a name and a role.
MeetTheTeamCardVertical|4x1|Hochkant|Upright plates|Hohe Karten mit Name und Aufgabe, das runde Bild sitzt unten.|Tall cards with a name and a role and the round picture at the foot.
MeetTheTeamOval|4x1|Hohe Porträts|Tall portraits|Hohes Bild mit runden Enden, darunter Name und Aufgabe.|A tall picture with round ends, a name and a role below.
AccentedPicture|4|Hauptbild und Nebenbilder|Main picture and side pictures|Der erste Punkt ist das große Bild, die weiteren stehen klein daneben.|The first point is the large picture, the others stand beside it, small.
CircularPictureCallout|4|Rundes Hauptbild|Round main picture|Linien führen vom großen runden Bild zu kleinen mit Text.|Lines lead from the large round picture to small ones with text.
AlternatingPictureBlocks|3|Bild und Text im Wechsel|Picture and text in turn|Bild und Text tauschen in jeder Zeile die Seite.|Picture and text change sides in every row.
AlternatingPictureCircles|3|Bild und Kreis im Wechsel|Picture and circle in turn|Bild und runder Text tauschen in jeder Zeile die Seite.|Picture and round text change sides in every row.
BendingPictureBlocks|3|Bild mit Textblock|Picture with a text block|Ein Textblock liegt links unten auf dem Bild.|A block of text lies on the lower left of the picture.
BendingPictureCaption|2|Bild mit Unterzeile|Picture with a line below|Eine Unterzeile liegt rechts unten auf dem Bild.|A caption lies on the lower right of the picture.
BendingPictureCaptionList|3|Bild mit Sprechblase|Picture with a speech bubble|Die Beschriftung steht in einer Sprechblase unter dem Bild.|The caption stands in a speech bubble below the picture.
BendingPictureSemiTransparentText|3|Bild hinter Glas|Picture behind glass|Ein durchscheinendes Band mit Text liegt auf dem Bild.|A translucent band of text lies on the picture.
BubblePictureList|3|Bilder in Blasen|Pictures in bubbles|Runde Bilder in verschiedenen Größen mit Text daneben.|Round pictures of different sizes with text beside them.
CaptionedPictures|3x1|Gerahmte Bilder|Framed pictures|Bild mit Rahmen, darunter Titel und Text.|A framed picture with title and text below.
FramedTextPicture|1|Text in Ecken|Text in corners|Der Text steht in Eckklammern neben seinem Bild.|The text stands in corner brackets beside its picture.
HexagonCluster|3|Bienenstock|Beehive|Waben mit Text und Waben mit Bildern liegen aneinander.|Hexagons with text and hexagons with pictures lie side by side.
PictureAccentBlocks|3|Versetzte Bilder|Staggered pictures|Quadratische Bilder steigen an, der Text läuft an ihrer Seite.|Square pictures climb with the text running along their side.
PictureAccentList|1x2|Zeilen mit Vorschaubild|Rows with thumbnails|Unter jedem Kopf stehen die Unterpunkte als Zeilen mit kleinem Bild.|The subpoints stand below every head as rows with a small picture.
PictureGrid|4|Kontaktbogen|Contact sheet|Quadratische Bilder, die Beschriftung steht darüber.|Square pictures with the caption above.
PictureLineup|3|Bilder in einer Reihe|Pictures in a line|Bilder nebeneinander, darunter Text, dazwischen Linien.|Pictures side by side with text below and rules between them.
pList1|4|Bild mit Beschriftung|Picture with a caption|Bilder mit Text darunter, ohne Reihenfolge.|Pictures with text below in no order.
pList2|3|Bilder über Karten|Pictures over cards|Ein Band mit Bildern liegt über den Karten mit Text.|A band of pictures lies over the cards of text.
SnapshotPictureList|1x1|Schnappschüsse|Snapshots|Bilder mit weißem Rand, Titel und Text daneben.|Pictures with a white border, title and text beside them.
SpiralPicture|5|Bilder im Goldenen Schnitt|Pictures in the golden section|Bilder werden in einer Spirale kleiner, die Texte stehen in der Legende. Bis zu fünf Punkte.|Pictures get smaller along a spiral, the texts stand in a legend. Up to five points.
TitledPictureBlocks|3x1|Bilder mit Titelzeile|Pictures with a title line|Titel, Bild und eine Karte mit Unterpunkten, die das Bild überlappt.|A title, a picture and a card of subpoints that overlaps it.
TitlePictureLineup|3x1|Titel, Bild, Text|Title, picture, text|Titel, Bild und Unterpunkte untereinander in Spalten.|A title, a picture and the subpoints one below the other in columns.
"""

# Where a program lists them: Office's names for its categories.
CATEGORIES = {
    "picture": ("AccentedPicture AlternatingPictureBlocks AlternatingPictureCircles BendingPictureBlocks BendingPictureCaption "
        "BendingPictureCaptionList BendingPictureSemiTransparentText BubblePictureList CaptionedPictures "
        "CircularPictureCallout FramedTextPicture HexagonCluster PictureAccentBlocks PictureAccentList PictureGrid "
        "PictureLineup SnapshotPictureList SpiralPicture TitledPictureBlocks TitlePictureLineup"),
    "timeline": ("AlternatingCircleProcess NumberedDotsHorizontal NumberedDotsVertical SmallDotsHorizontal SmallDotsVertical"),
    "list": ("AlternatingHexagons bList2 BlockDescendingList default hList1 hList2 hList3 hList6 hList7 hList9 "
        "IconCircleLabelList IncreasingCircleProcess list1 lProcess2 PictureStrips PieProcess pList1 pList2 "
        "SquareAccentList VerticalAccentList VerticalActionList VerticalCircleList VerticalCurvedList vList2 vList3 "
        "vList4 vList5"),
    "relationship": ("arrow1 arrow3 arrow4 arrow5 arrow6 balance1 chart3 CircleRelationship cycle4 equation1 equation2 funnel1 gear1 "
        "OpposingIdeas PlusandMinus radial1 radial2 radial3 radial4 radial5 RadialCluster ReverseList target1 target2 "
        "target3 venn1 venn2 venn3"),
    "process": ("arrow2 AscendingPictureAccentProcess bProcess2 bProcess3 bProcess4 BulletTimeline BulletTimelineInverted "
        "chevron1 chevron2 CircleAccentTimeline CircleArrowProcess DescendingProcess hChevron3 hProcess10 hProcess11 "
        "hProcess3 hProcess4 hProcess6 hProcess7 hProcess9 IncreasingArrowsProcess lProcess1 lProcess3 "
        "NumberedLinearArrowProcess PhasedProcess process1 process2 process3 process4 process5 RandomtoResultProcess "
        "StepDownProcess StepUpProcess SubStepProcess vList6 vProcess5"),
    "hierarchy": ("CirclePictureHierarchy HalfCircleOrganizationChart hierarchy1 hierarchy2 hierarchy3 hierarchy4 hierarchy5 "
        "hierarchy6 HorizontalMultiLevelHierarchy HorizontalOrganizationChart LinedList NameandTitleOrganizationalChart "
        "orgChart1"),
    "cycle": ("cycle1 cycle2 cycle3 cycle5 cycle6 cycle7 cycle8 radial6"),
    "textcard": ("HorizontalActionList NumberedTitleCardList NumberedTitleList TextCardShortLine TextCardShortLineNumber "
        "TextCardShortLineQuote TextCardShortLineWide TextCardSideLineIcon TextCardSideLineNumbered "
        "TextCardSideLineQuote TextCardSideLineWideImage"),
    "matrix": ("matrix1 matrix2 matrix3"),
    "meettheteam": ("MeetTheTeam MeetTheTeamCard MeetTheTeamCardVertical MeetTheTeamOval"),
    "pyramid": ("pyramid1 pyramid2 pyramid3 pyramid4"),
}

ENTRIES = {}
for _line in LAYOUTS.strip().splitlines():
    _key, *_rest = _line.split("|")
    if len(_rest) != 5 or _key in ENTRIES:
        raise ValueError("catalog: " + _line)
    ENTRIES[_key] = tuple(_rest)
CATEGORY = {key: category for category, keys in CATEGORIES.items() for key in keys.split()}
if CATEGORY.keys() != ENTRIES.keys():
    raise ValueError("catalog: categories do not match")

# Layouts that number their points. The number is the text of the transition behind a point.
NUMBERED = {"AlternatingCircleProcess", "NumberedDotsHorizontal", "NumberedDotsVertical", "NumberedLinearArrowProcess", "NumberedTitleCardList",
            "NumberedTitleList", "TextCardShortLineNumber", "TextCardSideLineNumbered"}
# Those that write 01, 02 … 10.
LEADING = {"NumberedTitleCardList", "TextCardShortLineNumber"}


# How many points a diagram takes, which is what Office's own layout of the same meaning takes: at the top | below a point at
# the top | below any deeper point. "7": no more than seven. "-/3": any number, but once a point has three Office puts a new
# one elsewhere, unless told to put it there. "-": any number.
LIMITS = """
7: AscendingPictureAccentProcess CircularPictureCallout SubStepProcess VerticalCurvedList venn2
7 | 0: chart3 cycle8 venn1
7 | 1 | 0: BlockDescendingList CircleArrowProcess IncreasingCircleProcess PieProcess target3
7/5: DescendingProcess
9: pyramid4
21 | 0: HexagonCluster
8 | 0: BubblePictureList
5: arrow2 SpiralPicture target1 vProcess5
5 | 1 | 0: radial2
5 | -/3 | 0: IncreasingArrowsProcess
4: funnel1
3 | 1 | 0: gear1
3 | 1 | 0: PhasedProcess
3/1: target2
2: arrow3
2 | 0: arrow4 arrow6 PlusandMinus ReverseList
2 | 4: balance1
2 | 1 | 0: OpposingIdeas
1: hList3 radial1 radial3 radial4 radial5 radial6
1 | 0: matrix1 matrix2 matrix3
1 | 5 | 0: CircleRelationship
1 | 7: RadialCluster
4 | 1: cycle4
- | 0: AlternatingPictureCircles bList2 chevron1 FramedTextPicture hList1 hList2 HorizontalActionList hProcess3 hProcess7 list1 PictureLineup process3 StepUpProcess vList2 NumberedDotsHorizontal NumberedDotsVertical SmallDotsHorizontal SmallDotsVertical TextCardShortLine TextCardShortLineNumber TextCardShortLineQuote TextCardShortLineWide TextCardSideLineIcon TextCardSideLineNumbered TextCardSideLineQuote TextCardSideLineWideImage
- | 1 | 0: AlternatingHexagons BulletTimeline BulletTimelineInverted CaptionedPictures chevron2 hProcess4 hProcess6 IconCircleLabelList MeetTheTeam MeetTheTeamCard MeetTheTeamCardVertical MeetTheTeamOval pyramid1 pyramid3 SnapshotPictureList StepDownProcess TitledPictureBlocks VerticalActionList vList5
- | -/4 | 0: PictureAccentList SquareAccentList
- | -/2: VerticalAccentList
-/3: lProcess3
-/1: hierarchy3
-/1 | -/3: hierarchy5 hierarchy6
-/1 | -/3 | -/3: CirclePictureHierarchy HalfCircleOrganizationChart hierarchy1 hierarchy2 hierarchy4 HorizontalMultiLevelHierarchy HorizontalOrganizationChart NameandTitleOrganizationalChart orgChart1
"""


def limits():
    """The limits by layout: for every level the most points and the number up to which new ones go there by themselves."""
    found = {}
    for line in LIMITS.strip().splitlines():
        levels, _, keys = line.partition(":")
        bounds = [(level.strip().partition("/")[0], level.strip().partition("/")[2]) for level in levels.split("|")]
        for key in keys.split():
            found[key] = [(None if most == "-" else int(most), int(wished) if wished else None if most == "-" else int(most)) for most, wished in bounds]
    if not found.keys() <= ENTRIES.keys():
        raise ValueError("catalog: limits for no layout: " + ", ".join(found.keys() - ENTRIES.keys()))
    return found


def sample(code):
    """The tree of a sample: a list of points, each the list of its subpoints ("aide": an assistant)."""
    if code == "tree":
        return [[[[], []], [[]]]]
    if code == "org":
        return [["aide", [], [], []]]
    if code == "bands":
        return [[[[], []], [[]]], [], [], []]
    if "," in code:
        return [[[] for _ in range(int(under))] for under in code.split(",")]
    points, _, under = code.partition("x")
    return [[[] for _ in range(int(under or 0))] for _ in range(int(points))]
