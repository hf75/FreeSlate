"""Produce local interactive PDF viewer fixtures for PdfViewerCheck."""
import argparse
from pathlib import Path
from test_layer_usage import spread
from test_navigation import two_pages
from test_pdf import stream


def destinations(rotation=90,modern=True):
    """Two unequal crops. Rotate and scale the second page relative to the first."""
    actions=[
        b"/Dest (end)",b"/Dest [5 0 R /Fit]",b"/Dest [5 0 R /FitH 80]",
        b"/Dest [5 0 R /FitV 65]",b"/Dest [5 0 R /FitR 100 180 250 260]",
        b"/Dest [5 0 R /FitB]",b"/Dest [5 0 R /FitBH 80]",b"/Dest [5 0 R /FitBV 65]",
        b"/Dest [3 0 R /XYZ null null 0]",
        b"/A << /S /GoTo /D [3 0 R /XYZ 44 575 1.5] >>",
        b"/Dest [5 0 R /XYZ null 80 null]",b"/Dest [5 0 R /XYZ 65 null null]"]
    annots=b" ".join(b"<< /Subtype /Link /Rect [20 %d 120 %d] /Border [0 0 0] %s >>" %
                     (650-i*45,690-i*45,a) for i,a in enumerate(actions))
    source=two_pages(
        b"/Names << /Dests << /Names [(end) [5 0 R /XYZ 395 590 2.25]] >> >> "
        b"/OpenAction << /S /GoTo /D [3 0 R /XYZ 44 575 1.5] >> /Outlines 6 0 R",
        b"/MediaBox [0 0 610 700] /Annots ["+annots+b"]",{
            4:stream(b"100 100 200 400 re f"),
            5:b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 480 650] /CropBox [10 20 410 620] "
              b"/Rotate %d /UserUnit 2 /Contents 8 0 R >>"%rotation,
            6:b"<< /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>",
            7:b"<< /Parent 6 0 R /Title (Detail) /Dest [5 0 R /FitR 100 180 250 260] >>",
            8:stream(b"100 120 200 300 re W n 60 100 260 400 re f")})
    return source.replace(b"%PDF-1.7",b"%PDF-2.0",1) if modern else source


def interactive():
    from test_annotations import annotations
    from test_appearance_iso import paint, modern
    return modern(annotations(
        b"/Subtype /Link /Rect [20 110 120 180] /QuadPoints [20 145 70 110 120 145 70 180] "
        b"/Dest [3 0 R /XYZ 0 200 2] /H /P /AP << /N 10 0 R /R 11 0 R /D 12 0 R >>",
        b"/Subtype /Text /Rect [210 130 260 180] /Contents (Note) /C [1 .5 0]",
        b"/Subtype /Widget /Rect [40 20 100 72] /T (enable) /FT /Btn /AS /Off /V /Off /H /N "
        b"/AP << /N << /Off 13 0 R /Yes 14 0 R >> >>",
        b"/Subtype /Widget /FT /Tx /Rect [125 30 180 65] /T (first) /V (A)",
        b"/Subtype /Widget /FT /Tx /Rect [210 30 265 65] /T (second) /V (B)",
        more={10:paint(b"1 0 0"),11:paint(b"0 1 0"),12:paint(b"0 0 1"),13:paint(b"1 1 0"),14:paint(b"0 1 1")},
        page=b"/Tabs /W /MediaBox [0 0 300 200]",
        acro=b"/Fields [7 0 R 8 0 R 9 0 R] /DA (/Cour 10 Tf 0 g)"))


def events():
    from test_appearance_iso import paint
    def hide(on=True):
        return b"<< /S /Hide /T 8 0 R /H "+(b"true" if on else b"false")+b" >>"
    return two_pages(b"/OpenAction << /S /Hide /T 9 0 R >>",
                     b"/MediaBox [0 0 400 620] /Annots [6 0 R 8 0 R 9 0 R]", {
        4: stream(b"",b""),
        5: b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 620] /Contents 4 0 R /AA << /O "+hide(False)+b" >> >>",
        6: b"<< /Type /Annot /Subtype /Text /F 2 /AA << /PO "+hide()+b" >> /Rect [20 20 80 80] >>",
        7: paint(b"1 0 0"),
        8: b"<< /Subtype /Square /Rect [10 10 110 80] /AP << /N 7 0 R >> >>",
        9: b"<< /Subtype /Square /Rect [120 110 220 180] /AP << /N 10 0 R >> >>",10:paint(b"0 1 0")})


def generate(folder):
    folder.mkdir(parents=True,exist_ok=True)
    (folder/"dest.pdf").write_bytes(destinations())
    from test_catalog_view import MODES, panel
    from test_presentation_frames import source as pref_file, FRAME, PREFER
    (folder/"preferences.pdf").write_bytes(pref_file(True,FRAME+PREFER+b" /Enforce [/PrintScaling] /FitWindow true /CenterWindow true"))
    (folder/"toolbar.pdf").write_bytes(pref_file(False,b"/HideToolbar true /HideMenubar true"))
    for mode in MODES:
        (folder/f"panel-{mode}.pdf").write_bytes(panel(mode,title=mode=="UseThumbs",zoom=mode=="UseThumbs"))
    from test_text_areas import words
    from test_fragments import pages
    from test_field_seeds import unsigned as pending_signature
    (folder/"signature-enrol.pdf").write_bytes(pending_signature(b"/Cert << /URL (https://example.invalid/enrol) >>"))
    from test_form_save import textbox
    from test_fdf import fdf
    (folder/"fragment-search.pdf").write_bytes(words())
    (folder/"fragment-comment.pdf").write_bytes(pages())
    (folder/"fragment-form.pdf").write_bytes(textbox(modern=True))
    (folder/"fragment-data.fdf").write_bytes(fdf(b"/Fields [<< /T (given) /V (FromFDF) >>]"))
    from test_signature_changes import initial
    from test_timestamp_policy import OfflineTrust
    OfflineTrust.setUpClass()
    from test_pades import author_form, policy as signature_policy, commitment, content_time
    (folder/"pades.pdf").write_bytes(author_form(OfflineTrust.author,extra=b"/Reason (duplicate)",
        signed_extra=[signature_policy(),commitment(),content_time(OfflineTrust.tsa)]))
    for level in (2,3):
        (folder/f"cert-note-{level}.pdf").write_bytes(initial(OfflineTrust.author,level))
    (folder/"interactive.pdf").write_bytes(interactive())
    from test_view_events import presentation
    (folder/"show.pdf").write_bytes(presentation(next_action=(
        b"/S /Trans /Trans << /S /Dissolve /D 10 >> /Next [<< /S /SetOCGState /State [/OFF 9 0 R] >>"
        b" << /S /Trans /Trans << /S /Wipe /D 1 >> >>]")))
    (folder/"events.pdf").write_bytes(events())
    from test_artwork import art, model, DEFAULT
    from test_media_resources import rich
    from test_prc import container, face, group
    comment=b" /MA [<< /Subtype /3DC /A1 [0 0 3] /TP [1 1 3] /TRL (Spot) /UT (A) /TB [4 1] >>]"
    (folder/"model.pdf").write_bytes(art((DEFAULT+comment,DEFAULT+b" /NA [<< /N (face) /O 0.4 >>]"),
                                         data=model(motion=True),stream=b'/AN << /Subtype /Linear /PC -1 >>',
                                         extra={7:stream(b"0 1 0 rg 0 0 100 80 re f",
                                              b"/Type /XObject /Subtype /Form /BBox [0 0 100 80] /Resources << >>")}))
    (folder/"model-prc.pdf").write_bytes(art(data=container(face(),tree=group(children=[1]))).replace(b"/Subtype /U3D",b"/Subtype /PRC"))
    (folder/"instances.pdf").write_bytes(rich(extra={
        8:stream(model(),b"/Type /EmbeddedFile /Subtype /model#2Fu3d"),
        13:b"<< /Name (primary) /Instances [15 0 R] >>",
        14:b"<< /Name (secondary) /Instances [15 0 R 16 0 R] >>",
        15:b"<< /Subtype /3D /Asset 7 0 R >>",
        17:b"<< /XN (render) /Snapshot 19 0 R "+DEFAULT+b" >>"}))
    from test_annex_examples import outlines
    (folder/"outline.pdf").write_bytes(outlines())
    from test_preseparated import separated
    (folder/"boundaries.pdf").write_bytes(separated(edits=[
        (3,b"/Resources",b"/TrimBox [10 10 110 80] /Resources"),
        (7,b"(Deep Blue)",b"/Deep#20Blue#20K#C3#BCste"),
        (7,b"/Separation /Deep#20Blue ",b"/Separation /Deep#20Blue#20K#C3#BCste ")]))
    from test_attribute_values import document as object_data
    (folder/"object-data.pdf").write_bytes(object_data())
    from test_print_fields import example as print_fields
    (folder/"print-fields.pdf").write_bytes(print_fields())
    from test_field_events import invoice,choice,forms
    from test_field_events import field as textfield
    (folder/"field-transfer.pdf").write_bytes(forms([
        textfield("town","Before",b"/Subtype /Widget /Rect [0 0 120 90]"),
        textfield("pin","",b"/Ff 8192"),textfield("private","HIDDEN",b"/Ff 4"),
        textfield("upload","C:/PRIVATE/path.txt",b"/Ff 1048576")
    ],widgets=b"5 0 R",modern=True))
    (folder/"field-transfer.fdf").write_bytes(fdf(
        b"/Fields [<< /T (town) /V (Now) >>] /Status (Reviewed) /JavaScript << /Before (PRIVATE) >>"))
    (folder/"field-rollback.fdf").write_bytes(fdf(
        b"/Fields [<< /T (town) /V (Lost) >> << /T (pin) /V (PRIVATE) >>]"))
    (folder/"field-rollback.xfdf").write_bytes(
        b'<xfdf xmlns="http://ns.adobe.com/xfdf/"><fields><field name="town"><value>Lost</value></field>'
        b'<field name="pin"><value>PRIVATE</value></field></fields></xfdf>')
    (folder/"invoice.pdf").write_bytes(invoice())
    from test_xfa_binding import REPEAT, RECORD, dynamic
    (folder/"dynamic.pdf").write_bytes(dynamic(REPEAT, RECORD).replace(b"%PDF-1.7",b"%PDF-2.0"))
    (folder/"options.pdf").write_bytes(choice())
    (folder/"options-edit.pdf").write_bytes(choice(flags=(3<<17) | (1<<22) | (1<<26),modern=True))
    from test_field_fit import entry as limited
    (folder/"field-limit.pdf").write_bytes(limited(True,w=33))
    many=b" ".join(b"(entry-%04d)"%i for i in range(3100))
    (folder/"options-large.pdf").write_bytes(forms(
        [b"<< /FT /Ch /T (list) /TU (Zugang) /Opt ["+many+b"] /V (entry-0001) >>",
         b"<< /FT /Tx /T (pin) /TU (Zugang) /Ff 8192 >>"]))
    from test_collection import portfolio, flat
    (folder/"collection.pdf").write_bytes(portfolio())
    from test_annotation_contracts import modified_sample
    (folder/"annotation-dates.pdf").write_bytes(modified_sample(True))
    from test_attachment_input import attachment_source
    (folder/"panel-FileAttachment.pdf").write_bytes(attachment_source(True))
    from test_play_input import playable
    (folder/"panel-DirectMedia.pdf").write_bytes(playable(True))
    from test_redaction_copy import redaction_source
    (folder/"marked-for-removal.pdf").write_bytes(redaction_source(True))
    from test_folder_depth import nested as deep_collection
    (folder/"collection-deep.pdf").write_bytes(deep_collection(126,initial=False))
    (folder/"collection-hidden.pdf").write_bytes(flat(False,b"/View /H"))
    (folder/"collection-initial.pdf").write_bytes(flat(True,b"/View /H /D (x)",portfolio(),name=b"selected.pdf"))
    from test_editions import example
    from test_requirements import declarations
    from test_compatibility_reader import future_pages
    (folder/"future.pdf").write_bytes(example(b"3.0"))
    (folder/"future-partial.pdf").write_bytes(future_pages(b"3.0",
        catalog=b"/ViewerPreferences << /HideWindowUI true >>",third=stream(b"NewInstruction 1 0 0 rg 0 0 120 90 re f")))
    (folder/"requested.pdf").write_bytes(declarations(b"<< /S /EnableJavaScripts /Penalty 20 >>"))
    (folder/"facing.pdf").write_bytes(spread())
    (folder/"rtl.pdf").write_bytes(spread(b"TwoPageRight",b"R2L"))


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("folder",type=Path)
    generate(cli.parse_args().folder)
