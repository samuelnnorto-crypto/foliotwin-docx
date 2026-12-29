"""End-to-end example, local import, export and small-screen checks in three engines."""
from pathlib import Path
import argparse, csv, io, tempfile, zipfile
from xml.etree import ElementTree as ET
from playwright.sync_api import sync_playwright

root=Path(__file__).resolve().parents[1]
def exercise(p, folder):
    def get(selector):
        return p.locator(selector)
    def click(selector):
        get(selector).click()
    def save(selector, name):
        with p.expect_download(timeout=9000) as record:
            click(selector)
        path=folder/name
        record.value.save_as(path)
        return path.read_bytes()
    def table(data):
        return list(csv.reader(io.StringIO(data.decode("utf-8-sig"))))

    get(".issue").first.wait_for()
    assert get(".issue").count()==3
    assert len(table(save("#report","qa.csv")))==15
    click("#old"); assert get("table.plain").count()==2
    click("#new");get("#tables").uncheck();assert get("table.plain").count()==2
    get("#tables").check()
    content=save("#download","styled.docx")
    doc="word/document.xml"
    with zipfile.ZipFile(root/"examples/field-guide.docx") as source, zipfile.ZipFile(io.BytesIO(content)) as formatted:
        assert set(formatted.namelist())==set(source.namelist())
        assert all(source.read(k)==formatted.read(k) for k in source.namelist() if k!=doc)
        alltext=lambda raw:[t.text for t in ET.fromstring(raw).iter() if t.tag.endswith('}t')]
        assert alltext(formatted.read(doc))==alltext(source.read(doc))
        assert b"tblHeader" in formatted.read(doc)
    for step in [3,2,1]:
        assert get(".issue").count()==step
        get(".issue").first.click();click("#fix");click("#save")
        if step==3:
            click("#undo")
            assert get(".issue").count()==3
            get(".issue").first.click();click("#fix");click("#save")
    assert not get(".issue").count()
    content=save("#download","reviewed.docx")
    with zipfile.ZipFile(io.BytesIO(content)) as corrected:
        xml=corrected.read(doc)
        assert b"80 mm" not in xml and b"{sensor_id}" not in xml and b"{probe_id}" in xml
    get("#file").set_input_files(folder/"reviewed.docx")
    p.wait_for_function("document.querySelector('#filename').textContent==='reviewed.docx'")
    assert get(".issue").count()==0
    get("#file").set_input_files(root/"examples/field-guide.docx")
    get(".issue").first.wait_for();get(".issue").first.click()
    assert not get("#fix").is_visible()
    get("#zhText").fill("桥墩 60 mm。");click("#save");assert get(".issue").count()==2
    click("#reset");p.wait_for_function("document.querySelectorAll('.issue').length===3")

    click("#lang")
    assert p.locator("html").get_attribute("lang")=="zh-CN"
    for width in (390,320,768,1024):
        p.set_viewport_size({"width":width,"height":824})
        p.evaluate("()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))")
        assert p.evaluate("document.documentElement.scrollWidth<=innerWidth+1"), (width,p.evaluate("document.documentElement.scrollWidth"))
    click("#lang")

def run():
    parser=argparse.ArgumentParser()
    parser.add_argument("--url",default=(root/"index.html").as_uri())
    parser.add_argument("--engine",nargs="+",default=["chromium","firefox","webkit"])
    args=parser.parse_args()
    with sync_playwright() as pw, tempfile.TemporaryDirectory() as directory:
        for engine in args.engine:
            browser=getattr(pw,engine).launch()
            try:
                p=browser.new_page(viewport={"width":1440,"height":940},accept_downloads=True)
                errors=[]
                requests=[]
                p.on("pageerror",lambda e:errors.append(str(e)))
                p.on("request",lambda r:requests.append((r.method,r.url)))
                p.set_default_timeout(6000)
                result=p.goto(args.url,timeout=35000)
                if args.url.startswith("https://"):
                    assert result and result.ok and result.body()==(root/"index.html").read_bytes()
                d=Path(directory)/engine
                d.mkdir()
                exercise(p,d)
                assert not errors,errors
                assert not [url for method,url in requests if method!="GET" or not(url==args.url or url.startswith(("data:","blob:")))],requests
                print(engine,browser.version,"ok",flush=True)
            finally:
                browser.close()
if __name__=="__main__":
    run()
