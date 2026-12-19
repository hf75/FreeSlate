"""ISO 32000-1/-2, 7.11.6, 12.3.5 including 12.3.5.3 (EC3 #477). Local portable collections."""
import base64
import hashlib
import io
import json
import os
import subprocess
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_associated import attachment, spec, version2
from test_attachment_validation import member


def string(text, utf8=False):
    data = (b"\xef\xbb\xbf" + text.encode()) if utf8 else b"\xfe\xff" + text.encode("utf-16be")
    return b"<" + data.hex().encode() + b">"


def flat(modern=True, entries=b"", data=None, key=b"(x)", name=b"x.bin", extra=b""):
    obj = {1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [" + key + b" 5 0 R] >> >> "
                          b"/Collection << " + entries + b" >>"),
           3: doc.page(b"/Resources << >>"), 5: spec(name, 6, extra),
           6: attachment(data if data is not None else b"file")}
    return version2(obj) if modern else core.pdf(extra=obj)


def portfolio(layout=b"[/Custom /Tree /D]", data=None, free=b"/Free [1 2 4 6 8 11]", tag=b"(<003>letter.pdf)"):
    payload = flat(False, b"/View /T /D (x)") if data is None else data
    thumb = core.stream(b"\x33\x44\x55", b"/Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB")
    return version2({
        1: doc.catalog(b"/Names << /EmbeddedFiles << /Names [" + tag + b" 5 0 R (<7>note.txt) 8 0 R "
                       b"(other) 11 0 R] /Private 11 >> /Dests << /Names [(home) [3 0 R /Fit]] >> >> "
                       b"/Collection 18 0 R /Lang (en)"),
        5: spec(b"fallback.pdf", 6, b"/UF (paper.pdf) /CI 7 0 R /Desc (letter) /Private (ok)"),
        6: core.stream(zlib.compress(payload), b"/Type /EmbeddedFile /Filter /FlateDecode /Subtype /application#2Fpdf "
                       b"/Params << /Size %d /CreationDate (D:202401) /ModDate (D:20240102) /Private 987 >>" % len(payload)),
        7: b"<< /Type /CollectionItem /title << /Type /CollectionSubitem /D (Zoo) /P (AAA) /Private 2 >> "
           b"/cost 10 /date (D:20240505120000+03'00') >>",
        8: spec(b"note.txt", 9, b"/CI 10 0 R"), 9: attachment(b"hello", b"/Params << /Size 5 >>"),
        10: b"<< /title (Bear) /cost 10 /date (D:20240505100000Z) >>",
        11: spec(b"other", 12, b"/CI 13 0 R"), 12: attachment(b"other"),
        13: b"<< /title << /P (Total) >> /cost 2 >>",
        14: b"<< /Type /Folder /Name (All) /ID 0 /Child 15 0 R " + free + b" /Private (root) >>",
        15: b"<< /Type /Folder /ID 3 /Name (Mail) /Parent 14 0 R /Next 16 0 R /CI << /title (Branch) >> "
            b"/Desc (letters) /Thumb 17 0 R /Private 99 >>",
        16: b"<< /Name (Notes) /ID 7 /Parent 14 0 R >>", 17: thumb,
        18: b"<< /Type /Collection /View /C /Navigator 19 0 R /Folders 14 0 R /D " + tag +
            b" /Schema 20 0 R /Split << /Direction /V /Position 31 >> /Colors << /Type /CollectionColors "
            b"/Background [0.92 0.96 1] /CardBackground [1 1 1] /CardBorder [.3 .4 .5] /PrimaryText [0 0 .1] "
            b"/SecondaryText [.1 .2 .3] >> /Sort << /S [/cost /date] /A [false] >> /Private 51 >>",
        19: b"<< /Type /Navigator /Layout " + layout + b" /Private 79 >>",
        20: b"""<< /Type /CollectionSchema
           /file << /Subtype /F /N (Name) /O 1 /E true >>
           /desc << /Subtype /Desc /N (Description) /O 2 /E true >>
           /cost << /Subtype /N /N (Cost) /O 3 /E true >>
           /title << /Subtype /S /N (Title) /O 4 /E true /Private 8 >>
           /date << /Subtype /D /N (Sent) /O 5 /E true >>
           /size << /Subtype /Size /N (Bytes) /O 6 /E true >>
           /zip << /Subtype /CompressedSize /N (Compressed) /O 7 >>
           /created << /Subtype /CreationDate /N (Created) /O 8 /E true >>
           /modified << /Subtype /ModDate /N (Modified) /O 9 /E true >>
           /locked << /Subtype /S /N (Internal) /O -1 /V false >> >>"""})


def action(op, **options):
    return dict(op=op, **options)


def value(key, text, id=0, **extra):
    return action("set", key=key, value=text, id=id, **extra)


def add(name, data=b"new", **extra):
    return action("add", name=name, bytes=base64.b64encode(data).decode(), **extra)


def run(source, steps, target=None, password="", create=False):
    request = source.with_suffix(".collection.json")
    request.write_text(json.dumps(dict(create=create, steps=steps)), encoding="utf-8")
    return subprocess.run([*core.CHECK, "collection", source, request, *([target] if target else [])],
                          timeout=60, capture_output=True, env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))


class TestCollection(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = checks.TestValidation.validate

    def execute(self, data, *steps, save=False, fail=False, password="", create=False):
        self.source.write_bytes(data)
        target = self.out / f"save{len(list(self.out.glob('save*.pdf')))}.pdf"
        result = run(self.source, steps, target if save else None, password, create)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(result.returncode, 2 if fail else 0, result.stderr.decode())
        if fail:
            self.assertFalse(target.exists())
            return result.stderr.decode()
        if save:
            self.saved = target.read_bytes()
            self.assertTrue(self.saved.startswith(data))
        self.state = json.loads(result.stdout)
        return self.state["Result"]

    def test_collection_tree_membership_and_nested_preview(self):
        data = portfolio()
        self.validate(data)
        listing, child, picture = self.execute(data, action("list"), action("open", id=0), action("thumbnail", id=3))
        self.assertEqual((listing["CurrentFolderId"], listing["SelectedItemId"]), (3, 0))
        self.assertEqual(listing["Layout"], "Tree")
        self.assertEqual(len(listing["Items"]), 1)
        self.assertEqual((child["Version"], child["PageCount"]), ("1.7", 1))
        self.assertEqual((child["Collection"]["View"], child["Collection"]["InitialItemId"]), ("T", 0))
        self.assertEqual((picture["Width"], picture["Height"]), (1, 1))
        self.assertIn("no PDF header", self.execute(data, action("open", id=1), fail=True))

    def test_collection_version_dependent_initial_fallback(self):
        for modern in (False, True):
            for d, choice in ((b"", "Container"), (b"/D /bad", "Container"), (b"/D (x)", "Item"),
                              (b"/D <FEFF0078>", "Item" if modern else "Container")):
                c = self.inspect(flat(modern, d))["Collection"]
                self.assertEqual(c["InitialTarget"], choice)
                self.assertEqual(c["InitialItemId"], 0 if choice == "Item" else None)
                self.assertEqual(c["InitialAttachmentIndex"], 0 if d == b"/D (x)" else None)
        empty = version2({1: doc.catalog(b"/Collection << /D (unknown) >>")})
        self.assertEqual(self.inspect(empty)["Collection"]["InitialTarget"], "Empty")
        missed = portfolio().replace(b"/D (<003>letter.pdf)", b"/D (<099>letter.pdf)")
        missed = missed.replace(b"/A [false]", b"/A [true ]")
        c = self.inspect(missed)["Collection"]
        self.assertEqual((c["InitialTarget"], c["InitialItemId"]), ("Item", 2))

    def test_collection_views_navigator_fallback_and_split_defaults(self):
        for view, orientation in (("T", "V"), ("H", "N"), ("D", "H")):
            c = self.inspect(flat(entries=b"/View /" + view.encode()))["Collection"]
            self.assertEqual((c["View"], c["Layout"], c["Orientation"]), (view, view, orientation))
            self.assertEqual(c["Divider"], None if view == "H" else 50)
            self.assertTrue(c["DefaultFields"])
            self.assertEqual([x["Subtype"] for x in c["Fields"]], ["F", "Size", "ModDate"])
        for name in ("FilmStrip", "FreeForm", "Tree", "Linear", "D", "T", "H"):
            data = portfolio(b"[/Unsupported /" + name.encode() + b" /Tree /D]")
            coll = self.inspect(data)["Collection"]
            self.assertEqual((coll["Layout"], coll["Orientation"], coll["Divider"]), (name, "V", 31))
            self.assertEqual(len(coll["Colors"]), 5)
        c = self.inspect(flat(entries=b"/View /C /Split << /Direction /N /Position 90 >>"))["Collection"]
        self.assertIsNone(c["Divider"])

    def test_collection_source_fields_and_subitems(self):
        payload = b"XYZ" * 100
        coll = self.inspect(portfolio(data=payload))["Collection"]
        self.assertEqual([i["Id"] for i in coll["Items"]], [0, 1, 2])
        self.assertEqual(coll["Fields"][0]["Key"], "locked")
        self.assertFalse(coll["Fields"][0]["Visible"])
        row = coll["Items"][0]
        self.assertEqual((row["Name"], row["FileName"], row["TreeName"]), ("paper.pdf", "letter.pdf", "<003>letter.pdf"))
        self.assertEqual((row["FolderId"], row["Tagged"]), (3, True))
        cells = row["Values"]
        for key, text in (("file","paper.pdf"),("size","300"),("zip", str(len(zlib.compress(payload)))),
                          ("desc","letter"),("created","D:202401"),("modified","D:20240102"),("title","AAAZoo")):
            self.assertEqual(cells[key]["Display"], text)
        self.assertEqual(coll["Folders"][1]["Values"]["title"]["Text"], "Branch")
        empty = coll["Items"][2]["Values"]["title"]
        self.assertEqual((empty["HasData"], empty["Display"]), (False,"Total"))

    def test_collection_filter_sort_and_selection_are_non_mutating(self):
        data = portfolio()
        top, sub, all_rows, picked = self.execute(data, action("go"), action("list"), action("go",id=7),
            action("list"), action("go"), action("order",keys=[["title", True]]), action("list",recursive=True),
            action("list",recursive=True,search="aaazoo"),save=True)
        self.assertEqual(self.saved, data)
        self.assertFalse(self.state["Modified"])
        self.assertEqual([i["Id"] for i in top["Items"]], [2])
        self.assertEqual([i["Id"] for i in sub["Items"]], [1])
        self.assertEqual([i["Id"] for i in all_rows["Items"]], [2,1,0])
        self.assertEqual([i["Id"] for i in picked["Items"]], [0])

    def test_collection_sort_boolean_applies_to_all_and_extra_flags_are_ignored(self):
        data = portfolio().replace(b"/A [false]", b"/A false  ")
        self.validate(data)
        self.assertEqual([i["Id"] for i in self.inspect(data)["Collection"]["Items"]], [1,0,2])
        cfg = (b"/Schema << /x << /Subtype /N /N (x) >> >> /Sort << /S [/x] /A [true false true] >>")
        for modern in (True, False):
            self.validate(flat(modern, cfg))

    def test_collection_utf8_and_utf16_keys_and_root_fallback(self):
        for key in (string("<003>株.pdf"), string("<003>株.pdf", True), b"(<3>a.pdf)"):
            item = self.inspect(member(config=b"/Collection << /Folders 7 0 R >>", tree=key+b" 5 0 R",
                extra={7:b"<< /ID 0 /Name (All) /Child 8 0 R >>",
                       8:b"<< /ID 3 /Name (Mail) /Parent 7 0 R >>"}))["Collection"]["Items"][0]
            self.assertEqual((item["FolderId"],item["Tagged"]), (3,True))
        for key in (b"(<-1>bad)", b"(<3>.)", b"(<>test)", b"(<2147483648>x)", b"(<2>x)", b"(flat)"):
            item = self.inspect(member(config=b"/Collection << /Folders 7 0 R >>", tree=key+b" 5 0 R",
                extra={7:b"<< /ID 3 /Name (All) >>"}))["Collection"]["Items"][0]
            self.assertEqual((item["FolderId"],item["Tagged"]), (3,False))

    def test_collection_validates_layout_split_and_edition(self):
        for layout in [b"[]", b"/Named", b"[/Tree /Custom]"]:
            self.validate(portfolio(layout), "attachment.navigatorFallback")
        self.validate(portfolio(b"[42 /D]"), "attachment.navigatorLayout")
        self.validate(flat(entries=b"/View /C /Navigator << /Layout /Tree >>"), "attachment.navigator")
        self.validate(flat(entries=b"/Colors << /Type /Invalid >> /Split << /Direction /T >>"),
                      "attachment.type", "attachment.split")
        self.validate(flat(entries=b"/Split << /Direction /V /Position 101 >>"),"attachment.split")
        self.validate(flat(False, b"/Split << /Direction /H >> /Schema << /x << /N (Zip) /Subtype /CompressedSize >> >>"),
                      "FeatureVersion")

    def test_collection_validates_folder_names_and_identity(self):
        def sibling(name, extra=b""):
            return member(config=b"/Collection << /Folders 7 0 R >>",
                          extra={7:b"<< /ID 0 /Name (Root) /Child 8 0 R >>",
                                 8:b"<< /ID 1 /Name "+name+b" /Parent 7 0 R "+extra+b" >>"})
        self.validate(sibling(b"(KEY)"), "attachment.folderCollision")
        self.validate(sibling(b"(ok)", b"/Desc 1 /Thumb [] /Free []"),
                      "attachment.folderDescription", "attachment.folderThumb", "attachment.folderFree")
        self.validate(sibling(b"(a/b)"), "attachment.folderName")
        self.validate(sibling(string("𐐀"*255)))
        self.validate(sibling(string("𐐀"*256)), "attachment.folderName")
        self.validate(portfolio(free=b"/Free [1 2 3 4]"), "attachment.folderFree")
        self.validate(portfolio(free=b"/Free [2 1]"), "attachment.folderFree")
        self.validate(portfolio(free=b"/Free [1 2 4]"), "attachment.folderFree")
        self.validate(portfolio(free=b"/Free [1.0 2]"), "attachment.folderFree")
        self.validate(portfolio(free=b"/Next 16 0 R"), "attachment.folderRoot")

    def test_collection_mutation_rejects_casefold_and_reserved_names_atomically(self):
        names = ["Straße", "ΟΣ", "𐐀", "ﬄ", "Keys"]
        collisions = ["STRASSE", "ος", "𐐨", "FFL", "keys"]
        invalid = ["", "a\0b", "x.", "a"*256] + ["a"+s+"b" for s in '/\\:*"<>|']
        commands = [action("go")] + [action("folder",name=name) for name in names]
        commands += [add(name, catch=True) for name in collisions + invalid]
        commands += [action("move-folder",id=3,parent=3,catch=True), action("drop-folder",id=0,catch=True),
                     action("drop-folder",id=3,catch=True), action("list")]
        results = self.execute(portfolio(), *commands, save=True)
        self.assertEqual(results[:5], [1,2,4,5,6])
        self.assertTrue(all(isinstance(x,dict) and "Error" in x for x in results[5:-1]))
        self.assertEqual(len(results[-1]["Folders"]), 7)
        self.validate(self.saved)

    def test_collection_allocates_returns_and_exhausts_folder_ids(self):
        results = self.execute(portfolio(free=b"/Free [5 5]"), action("folder",name="first"),
            action("folder",name="exhausted",catch=True), action("drop-folder",id=5),
            action("folder",name="again"),save=True)
        self.assertEqual(results, [5,{"Error":"InvalidOperationException"},5])
        self.validate(self.saved)
        self.assertIn("No free",self.execute(self.saved, action("folder",name="none"),fail=True,save=True))
        self.assertEqual(self.execute(portfolio(free=b""), action("folder",name="derived")), [1])

    def test_collection_edit_cells_prefix_and_derived_values(self):
        entry = self.execute(portfolio(),value("title","Überweisung",prefix="Re: "),
            value("cost","-1.25",prefix="EUR "),value("date","D:20250101"),
            value("desc","Eigene Post"),value("created","D:199702"),value("modified","D:20260405"),
            value("file","Kopie.pdf"),action("list"),save=True)[0]["Items"][0]
        self.assertEqual(entry["Values"]["cost"]["Display"], "EUR -1.25")
        self.validate(self.saved)
        copy = self.inspect(self.saved)["Collection"]
        self.assertEqual(copy["InitialDocument"], "<3>Kopie.pdf")
        row = next(i for i in copy["Items"] if i["TreeName"] == copy["InitialDocument"])
        self.assertEqual((row["Name"],row["Description"]),("Kopie.pdf","Eigene Post"))
        self.assertEqual(row["Values"],entry["Values"])
        self.assertEqual(row["Values"]["title"]["Display"], "Re: Überweisung")
        self.assertEqual(self.execute(self.saved,action("open",id=row["Id"]))[0]["Version"],"1.7")

    def test_collection_invalid_edits_leave_save_identical(self):
        data = portfolio()
        commands = [value(key, text, catch=True) for key,text in (
            ("date","D:20230229"), ("date","2024-01-01"),("cost","NaN"),("cost","-."),
            ("cost","1e4"), ("cost","12,9"),("locked","x"),("size","400"),("zip","2"),
            ("file","a/b"),("file",None),("not_a_field","text"))]
        commands += [value("desc","x",prefix="prefix",catch=True),action("move-folder",id=0,parent=7,catch=True),
                     action("layout",name="Custom",catch=True),action("order",keys=[["none",True]],catch=True)]
        r = self.execute(data, *commands, save=True)
        self.assertEqual(len(r),len(commands))
        self.assertTrue(all("Error" in i for i in r))
        self.assertEqual(self.saved,data)

    def test_collection_column_layout_and_order_persist(self):
        self.execute(portfolio(),action("column",key="title",name="Titre",hidden=True,id=-50),
                     action("layout",name="FilmStrip"),action("split",name="H",position=22.5),
                     action("order",keys=[["cost",True],["title",False]],persist=True),save=True)
        self.validate(self.saved)
        c = self.inspect(self.saved)["Collection"]
        self.assertEqual((c["Layout"], c["Orientation"], c["Divider"]), ("FilmStrip","H",22.5))
        self.assertEqual((c["Fields"][0]["Name"],c["Fields"][0]["Visible"]),("Titre",False))
        self.assertEqual([x["Name"] for x in c["Items"]],["other","paper.pdf","note.txt"])
        self.execute(self.saved,action("layout",name="H"),action("initial"),action("split",name="N"),save=True)
        result = self.inspect(self.saved)["Collection"]
        self.assertEqual((result["Layout"],result["InitialTarget"],result["HasNavigator"],result["Divider"]),
                         ("H","Container",False,None))

    def test_collection_folder_metadata_move_and_reopening(self):
        data = portfolio()
        self.execute(data,action("go"),action("folder",name="Archive"),action("move-folder",id=3,parent=1),
            action("move",id=0,parent=1,name="Andere.pdf"),action("rename",id=3,name="Post"),
            value("desc","Mail archive",id=3,folder=True), value("title","Group",id=1,folder=True,prefix="A "),
            action("move-folder",id=1,parent=3,catch=True),save=True)
        self.validate(self.saved)
        copy = self.inspect(self.saved)["Collection"]
        self.assertEqual(copy["InitialDocument"],"<1>Andere.pdf")
        by_id = {i["Id"]:i for i in copy["Folders"]}
        self.assertEqual(by_id[3]["ParentId"],1)
        self.assertEqual(by_id[3]["Description"],"Mail archive")
        self.assertEqual(by_id[3]["Name"],"Post")
        self.assertTrue(by_id[3]["HasThumbnail"])
        self.assertEqual(by_id[1]["Values"]["title"]["Display"],"A Group")
        self.assertTrue(all(by_id[id]["ModificationDate"].startswith("D:") for id in (0,1,3)))
        self.assertEqual(by_id[7]["ModificationDate"],"")
        self.assertEqual(next(i["FolderId"] for i in copy["Items"] if i["Name"]=="paper.pdf"),1)

    def test_collection_flat_promotion_respects_previously_unknown_tag(self):
        r = self.execute(flat(),action("folder",name="All"),action("folder",name="Child"),
            action("move",id=0,parent=1),action("initial",id=0),save=True)
        self.assertEqual(r,[0,1])
        self.validate(self.saved)
        self.assertEqual(self.inspect(self.saved)["Collection"]["InitialDocument"],"<1>x.bin")
        data = portfolio(tag=b"(<001>letter.pdf)")
        self.execute(data,action("folder",name="New ID",parent=0),save=True)
        self.validate(self.saved)
        c = self.inspect(self.saved)["Collection"]
        self.assertEqual(c["InitialDocument"],"<0>paper.pdf")
        self.assertEqual(next(i["FolderId"] for i in c["Items"] if i["Name"]=="paper.pdf"),0)

    def test_collection_file_add_remove_and_starting_key(self):
        payload = flat()
        self.execute(portfolio(),add("Bär.pdf",payload,type="application/pdf"),action("initial",id=3),
                     action("remove",id=1),save=True)
        self.validate(self.saved)
        c = self.inspect(self.saved)["Collection"]
        self.assertEqual(c["InitialDocument"],"<3>Bär.pdf")
        self.assertSetEqual({i["Name"] for i in c["Items"]},{"Bär.pdf","other","paper.pdf"})
        row = next(i for i in c["Items"] if i["Name"]=="Bär.pdf")
        self.assertEqual(row["Values"]["zip"]["Number"],len(payload))
        self.assertEqual(self.execute(self.saved,action("open",id=row["Id"]))[0]["Version"],"2.0")
        self.execute(self.saved,action("remove",id=row["Id"]),save=True)
        self.validate(self.saved)
        self.assertEqual(self.inspect(self.saved)["Collection"]["InitialTarget"],"Container")

    def test_collection_pdf17_creation_and_object_stream_catalog(self):
        for data in (core.pdf(extra={3:doc.page(b"/Resources << >>")}),core.compressed()):
            r = self.execute(data,add("Paper.pdf",portfolio(),type="application/pdf"),
                action("add-column",key="tag",type="S",name="Tag",id=4),
                action("add-column",key="kind",type="Desc",name="Kind",id=5),
                value("tag","Category"),value("kind","Documents"),action("initial",id=0),
                action("folder",name="only in 2.0",catch=True),action("layout",name="Tree",catch=True),
                action("layout",name="T"),create=True,save=True)
            self.assertEqual(r,[0,{"Error":"NotSupportedException"},{"Error":"ArgumentException"}])
            self.assertIn(b"/Prev",self.saved[len(data):])
            c = self.inspect(self.saved)["Collection"]
            self.assertEqual((c["InitialDocument"],c["Layout"]),("Paper.pdf","T"))
            self.assertEqual(c["Items"][0]["Values"]["tag"]["Text"],"Category")
            self.assertEqual(c["Items"][0]["Values"]["kind"]["Text"],"Documents")
            self.assertEqual(self.execute(self.saved,action("open",id=0))[0]["Collection"]["RootId"],0)

    def test_collection_alias_copy_does_not_change_other_memberships(self):
        config = b"/Collection << /D (b) /Schema << /title << /Subtype /S /N (Title) /E true >> >> >>"
        data = member(b"/CI 7 0 R",extra={7:b"<< /title (old) >>"},config=config,tree=b"(a) 5 0 R (b) 5 0 R")
        self.execute(data,value("title","new",id=1), save=True)
        self.validate(self.saved)
        c = self.inspect(self.saved)["Collection"]
        self.assertEqual([x["Values"]["title"]["Text"] for x in c["Items"]],["old","new"])
        self.assertEqual(c["InitialItemId"],1)
        self.execute(self.saved,value("title",None,id=1),save=True)
        self.assertNotIn("title",self.inspect(self.saved)["Collection"]["Items"][1]["Values"])

    def test_collection_requires_unambiguous_members_and_folder_links(self):
        duplicate = member(config=b"/Collection << >>",tree=b"(x) 5 0 R (x) 5 0 R")
        bad = portfolio().replace(b"/Parent 14 0 R",b"/Parent 15 0 R",1)
        cycle = portfolio().replace(b"/Next 16 0 R",b"/Next 15 0 R")
        for data in (duplicate,bad,cycle,portfolio(free=b"/Free [3 3]")):
            self.execute(data,action("layout",name="T"),fail=True,save=True)

    def test_collection_permission_signature_and_wrapper_guards(self):
        from cryptography.hazmat.primitives.asymmetric import ec
        from test_security_iso import standard, secure, aes_stream
        from test_signatures import signed
        encrypted, key = standard("reader",permissions=-12)
        data = secure(aes_stream(key,core.RED),{5:encrypted})
        self.assertIn("permissions",self.execute(data,add("x"),create=True,password="reader",save=True,fail=True))
        self.execute(data,add("x"),create=True,password="owner",save=True)
        signed_data, _ = signed(ec.generate_private_key(ec.SECP256R1()))
        self.assertIn("signed",self.execute(signed_data,add("x"),create=True,save=True,fail=True))
        wrapper = member(b"/EP << /Subtype /Standard >> /AFRelationship /EncryptedPayload",
                         config=b"/AF [5 0 R] /Collection << /View /H /D (key) >>")
        self.assertIn("wrappers",self.execute(wrapper,action("layout",name="T"),save=True,fail=True))

    def test_collection_embedded_encryption_and_compressed_size(self):
        from test_security_iso import standard, secure, aes_stream
        from test_gcm import protected
        payload = flat(entries=b"/View /T")
        full, key = standard("reader")
        files, _ = standard("reader",fields=b"/StmF /Identity /StrF /Identity /EFF /StdCF")
        for data, size in [(secure(aes_stream(key,core.RED), {5:full}), (len(payload)//16+2)*16),
                           (secure(core.RED,{5:files}), (len(payload)//16+2)*16),
                           (protected()[0], len(payload)+28)]:
            self.execute(data,add("child.pdf",payload,type="application/pdf"),
                         action("add-column",key="zip",name="Stored",type="CompressedSize",id=5),
                         action("initial",id=0),create=True,password="reader",save=True)
            self.assertNotIn(payload,self.saved)
            child, row = self.execute(self.saved,action("open",id=0),action("list"),password="reader")
            self.assertEqual(child["Collection"]["View"],"T")
            self.assertEqual(row["Items"][0]["Values"]["zip"]["Number"],size)

    def test_collection_large_balanced_name_tree_and_binary_keys(self):
        original = flat(key=b"<00ff00>",entries=b"/D <00ff00>")
        self.execute(original,*[add(f"item{i:03}") for i in range(129)],save=True)
        self.validate(self.saved)
        coll = self.inspect(self.saved)["Collection"]
        self.assertEqual(len(coll["Items"]),130)
        self.assertEqual(coll["InitialAttachmentIndex"],0)
        self.assertIn(b"/Limits",self.saved[len(original):])

    def test_collection_no_output_overwrite(self):
        self.source.write_bytes(portfolio())
        dest = self.out / "existing.pdf"
        dest.write_bytes(b"protected")
        proc = run(self.source,[action("layout",name="H")],dest)
        self.assertEqual(proc.returncode,2)
        self.assertEqual(dest.read_bytes(),b"protected")
