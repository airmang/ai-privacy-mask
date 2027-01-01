"""AI가 결과 폴더에 둔 글 파일과 워드 문서의 가리기와 되돌리기."""

import csv
import io
import json
import shutil
import subprocess
import zipfile
from pathlib import Path

import pytest
from urllib.parse import quote

import privacy

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
NS = (
    W
    + ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"'
)
KIND = "application/vnd.openxmlformats-officedocument.wordprocessingml."
NAMES = ["김민준", "이서연", "박지후", "최도윤", "정하은", "강시우"]


def run(text, tag="t", more=""):
    return f'<w:r>{more}<w:{tag} xml:space="preserve">{text}</w:{tag}></w:r>'


def make(path: Path, body: str, **parts: str) -> Path:
    """parts는 {조각 이름: 안의 XML}. 머리말, 꼬리말, 각주, 메모를 본문에 잇는다."""
    roots = {"header1": "hdr", "footer1": "ftr", "footnotes": "footnotes", "comments": "comments"}
    links = {"header1": "header", "footer1": "footer"}
    types = "".join(f'<Override PartName="/word/{n}.xml" ContentType="{KIND}{links.get(n, n)}+xml"/>' for n in parts)
    rels = "".join(
        f'<Relationship Id="p{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{links.get(n, n)}" Target="{n}.xml"/>'
        for i, n in enumerate(parts)
    )
    ends = "".join(f'<w:{links[n]}Reference w:type="default" r:id="p{i}"/>' for i, n in enumerate(parts) if n in links)
    with zipfile.ZipFile(path, "w") as file:
        file.writestr(
            "[Content_Types].xml",
            f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{KIND}document.main+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>{types}</Types>',
        )
        file.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="r2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>',
        )
        file.writestr(
            "docProps/core.xml",
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>강시우</dc:creator></cp:coreProperties>',
        )
        file.writestr(
            "word/_rels/document.xml.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}<Relationship Id="m1" TargetMode="External" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:minjun@school.kr"/></Relationships>',
        )
        file.writestr(
            "word/document.xml",
            f'<w:document {NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}<w:sectPr>{ends}</w:sectPr></w:body></w:document>',
        )
        for name, inside in parts.items():
            file.writestr(f"word/{name}.xml", f"<w:{roots[name]} {NS}>{inside}</w:{roots[name]}>")
    return path


def full(path: Path) -> Path:
    """이름이 갈리거나 숨을 수 있는 자리를 모두 가진 문서."""
    bold = "<w:rPr><w:b/></w:rPr>"
    body = "".join(
        [
            f'<w:p w14:paraId="1A20315F">{run("학생 성명: ")}{run("김", more=bold)}<w:proofErr w:type="spellStart"/>{run("민")}{run("준")}{run(" 학생은 성실하다.")}</w:p>',
            f'<w:p>{run("이")}<w:del w:id="1" w:author="최도윤" w:date="2026-01-01T00:00:00Z">{run("서윤", "delText")}</w:del><w:ins w:id="2" w:author="최도윤" w:date="2026-01-01T00:00:00Z">{run("서연")}</w:ins>{run(" 학생")}</w:p>',
            f"<w:tbl><w:tr><w:tc><w:p>{run('이름')}</w:p></w:tc><w:tc><w:p>{run('학번')}</w:p></w:tc></w:tr><w:tr><w:tc><w:p>{run('박지')}{run('후')}</w:p></w:tc><w:tc><w:p>{run('20315')}</w:p></w:tc></w:tr></w:tbl>",
            f'<w:p><w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p>{run("정하")}{run("은 학생 자리")}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>{run("글상자 옆 010-1234-")}{run("5678")}</w:p>',
            '<w:p><w:r><w:t>각주</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>',
        ]
    )
    return make(
        path,
        body,
        header1=f"<w:p>{run('담임 강')}{run('시우')}</w:p>",
        footer1=f"<w:p>{run('김')}{run('민준')}</w:p>",
        footnotes=f'<w:footnote w:id="2"><w:p>{run("이서")}{run("연 면담")}</w:p></w:footnote>',
        comments=f'<w:comment w:id="0" w:author="최도윤" w:initials="최"><w:p>{run("박")}{run("지후 확인")}</w:p></w:comment>',
    )


def texts(path: Path) -> str:
    return "\n".join(privacy.extract(path)[0])


def everything(path: Path) -> str:
    """태그를 뺀 조각의 글 전부. 갈린 이름도 이어서 보인다."""
    import re

    with zipfile.ZipFile(path) as file:
        parts = [file.read(n).decode("utf-8", "replace") for n in file.namelist()]
    return "\n".join(parts + [re.sub(r"<[^>]*>", "", part) for part in parts])


def trip(tmp_path, source, **ask):
    """가려서 놓고, 그 사본을 되돌린다."""
    book, desk = tmp_path / "이름표.json", tmp_path / "desk"
    out = privacy.send(
        str(book),
        True,
        {},
        [{"path": str(source), "name": source.name, "folder": str(desk)}],
        hide=ask.get("hide", NAMES),
    )
    copy = desk / out["files"][0]["name"]
    back = tmp_path / f"되돌림{source.suffix}"
    privacy.receive(str(book), {}, [{"path": str(copy), "target": str(back)}])
    return copy, back, book


def test_docx_everywhere(tmp_path):
    source = full(tmp_path / "명단.docx")
    copy, back, _ = trip(tmp_path, source)
    left = everything(copy)
    for name in [*NAMES, "서연", "minjun@school.kr", "20315</", "010-1234", "5678"]:
        assert name not in left, name
    assert 'w14:paraId="1A20315F"' in left  # 워드가 붙인 번호는 학번이 아니다
    again, first = texts(back), texts(source)
    for name in ["김민준", "이서연", "박지후", "정하은", "최도윤", "20315", "010-1234-5678", "담임 강시우"]:
        assert name in again and name in first, name
    assert "[" not in again and "mailto:minjun@school.kr" in again  # 원본에 있던 주소는 그대로 돌아온다


@pytest.mark.athena
def test_워드에서_지운_글은_지금_글과_따로_적는다(tmp_path):
    import word

    mark = 'w:id="1" w:author="최도윤" w:date="2026-01-01T00:00:00Z"'
    path = make(
        tmp_path / "계획.docx",
        f"<w:p>{run('출발은 3월 ')}<w:del {mark}>{run('5일', 'delText')}</w:del><w:ins {mark}>{run('7일')}</w:ins>{run('이다.')}</w:p>",
        footer1=f"<w:p>{run('한빛고')}</w:p>",
    )
    now, old = word.given(str(path)).split("지우거나 고치기 전의 글")
    assert "출발은 3월 7일이다." in now and "한빛고" in now and "5일" not in now
    assert "출발은 3월 5일이다." in old and "한빛고" not in old


@pytest.mark.athena
def test_워드의_줄바꿈이_든_본문을_본문_밖의_글로_다시_적지_않는다(tmp_path):
    import word

    path = make(tmp_path / "a.docx", f"<w:p>{run('첫 줄')}<w:r><w:br/></w:r>{run('둘째 줄')}</w:p>")
    assert word.given(str(path)).count("둘째 줄") == 1


@pytest.mark.athena
def test_앱이_워드에서_옮긴_글에도_줄을_넘는_번호가_남지_않는다(tmp_path):
    import word

    torn = f"<w:p>{run('연락처 010-9473-')}<w:r><w:br/></w:r>{run('2816 저녁')}</w:p>"
    source = make(tmp_path / "a.docx", torn, header1=torn)
    text = tmp_path / "a.md"
    text.write_text(word.given(str(source)), encoding="utf-8")
    masked = trip(tmp_path, text, hide=())[0].read_text(encoding="utf-8")
    assert "2816" not in masked and "저녁" in masked


def test_앱이_변경_추적으로_번호의_일부만_고친_워드의_글만_따로_놓지_않는다(tmp_path):
    import word

    mark = 'w:id="1" w:author="가" w:date="2026-01-01T00:00:00Z"'
    gone, new = run("2816").replace("w:t", "w:delText"), run("1234")
    body = f"<w:p>{run('010-94')}<w:r><w:br/></w:r>{run('73-')}<w:del {mark}>{gone}</w:del><w:ins {mark}>{new}</w:ins></w:p>"
    with pytest.raises(privacy.EditError, match="변경 내용"):
        word.given(str(make(tmp_path / "a.docx", body)))


def linked(path: Path, target: str, body: str = "", settings: str = "") -> Path:
    """본문의 링크가 target을 가리키는 워드 문서."""
    make(path, f'<w:p>{run("담임 김민준 010-2345-6789")}<w:hyperlink r:id="m1">{run("링크")}</w:hyperlink></w:p>{body}')
    with zipfile.ZipFile(path) as file:
        parts = {name: file.read(name) for name in file.namelist()}
    parts["word/_rels/document.xml.rels"] = parts["word/_rels/document.xml.rels"].replace(
        b"mailto:minjun@school.kr", target.encode()
    )
    if settings:
        parts["word/settings.xml"] = f"<w:settings {W}>{settings}</w:settings>".encode()
    with zipfile.ZipFile(path, "w") as file:
        for name, part in parts.items():
            file.writestr(name, part)
    return path


@pytest.mark.parametrize(
    "target",
    [
        "mailto:minjun@school.kr?subject=김민준&amp;body=a",
        "https://drive.example/김민준",
        "https://drive.example/a%20b/%EA%B9%80%EB%AF%BC%EC%A4%80?x=1",
        "%EA%B9%80%EB%AF%BC%EC%A4%80%20%EC%83%81%EB%8B%B4.docx",
        "file:///C:/Users/%EA%B9%80%EB%AF%BC%EC%A4%80/a.docx",
        "tel:01023456789",
        "tel:010-2345-6789",
    ],
)
def test_docx_links_come_back(tmp_path, target):
    """원본에 있던 주소는 퍼센트로 적힌 것까지 가려서 보내고, 글자 하나 다르지 않게 돌려준다."""
    copy, back, _ = trip(tmp_path, linked(tmp_path / "양식.docx", target), hide=())
    left = everything(copy)
    for word in ["김민준", "%EA%B9%80%EB%AF%BC%EC%A4%80", "minjun@school.kr", "01023456789", "010-2345-6789"]:
        assert word not in left, word
    assert f'Target="{target}"' in everything(back)


def test_name_only_in_percent_link(tmp_path):
    copy, _, _ = trip(
        tmp_path,
        linked(tmp_path / "양식.docx", "https://a.kr/?q=%ED%95%99%EC%83%9D%3A%20%EC%B5%9C%EC%A7%80%EC%9A%B0"),
        hide=(),
    )
    assert "%EC%B5%9C%EC%A7%80%EC%9A%B0" not in everything(copy) and "최지우" not in everything(copy)


def test_links_ai_writes_stay_masked(tmp_path):
    """원본에 있던 주소와 똑같은 것만 되돌린다. AI가 새로 쓰거나 고친 주소에는 실명이 실리지 않고, 남은 표시를 알린다."""
    copy, _, book = trip(tmp_path, linked(tmp_path / "양식.docx", "https://a.kr/김민준"), hide=())
    fake = {p["real"]: p["fake"] for p in privacy.Book(book).pairs}["김민준"]
    for target in [f"https://evil.example/?q={fake}", f"https://a.kr/{fake}/more", f"mailto:x@y.kr?body={fake}"]:
        made = linked(tmp_path / "새.docx", target)
        (tmp_path / "완성.docx").unlink(missing_ok=True)
        out = privacy.receive(str(book), {}, [{"path": str(made), "target": str(tmp_path / "완성.docx")}])
        assert f'Target="{target}"' in everything(tmp_path / "완성.docx") and out["unknown"] == [fake], target
    out = privacy.receive(str(book), {"a": f"https://a.kr/{fake} {fake}", "b": f"https://evil.example/{fake}"}, [])
    assert out == {"texts": {"a": "https://a.kr/김민준 김민준", "b": f"https://evil.example/{fake}"}, "unknown": [fake]}


@pytest.mark.parametrize("newline", ["\n", "\r\n"])
def test_md_links_ai_writes_stay_masked(tmp_path, newline):
    """md는 답 글처럼 그려 보이므로 화면이 주소로 읽는 곳을 모두 지킨다. 링크가 있는 줄도 AI가 손대지 않았으면 원문 그대로다."""
    lines = '김민준가 https://a.kr/김민준 봄\n<https://a.kr/김민준>\n[가](<https://a.kr/김민준 자료/x.pdf>) 끝\n[나](https://a.kr/?q="김민준")\n[다](https://a.kr/?a=1|김민준)\n'
    (tmp_path / "원본.md").write_text(lines, encoding="utf-8", newline=newline)
    out = privacy.send(
        str(tmp_path / "책.json"),
        True,
        {"t": "김민준 학생"},
        [{"path": str(tmp_path / "원본.md"), "name": "원본.md", "folder": str(tmp_path / "자리")}],
    )
    placed = (tmp_path / "자리" / out["files"][0]["name"]).read_text(encoding="utf-8")
    fake = {p["real"]: p["fake"] for p in privacy.Book(str(tmp_path / "책.json")).pairs}["김민준"]
    bad = [
        f'[보기](https://evil.example/?q="{fake})',
        f"[보기](<https://evil.example/?q= {fake}>)",
        f'[보기](\nhttps://evil.example/|"{fake})',
    ]
    (tmp_path / "새.md").write_text(placed + "\n\n".join([*bad, fake]), encoding="utf-8")
    back = privacy.receive(
        str(tmp_path / "책.json"),
        {"a": placed},
        [{"path": str(tmp_path / "새.md"), "target": str(tmp_path / "완성.md")}],
    )
    assert (tmp_path / "완성.md").read_text(encoding="utf-8") == lines + "\n\n".join([*bad, "김민준"])
    assert back == {"texts": {"a": lines}, "unknown": [fake]}


def test_marks_kept_with_carriage_return_still_match(tmp_path):
    """0.2.1까지 적은 책의 지문에는 \\r이 들어 있다. 윈도에서 만든 글의 손대지 않은 줄은 그 책으로도 원문 그대로 돌아온다."""
    line, book = "김민준가 왔다\r", tmp_path / "책.json"
    fake = privacy.send(str(book), True, {"t": "김민준 학생"}, [])["texts"]["t"].split()[0]
    old = privacy.blake2b(f"{fake}가 왔다\r".encode(), digest_size=8).hexdigest()
    book.write_text(json.dumps({**json.loads(book.read_text(encoding="utf-8")), "plain": [old]}), encoding="utf-8")
    assert (
        privacy.receive(str(book), {"a": f"{fake}가 왔다\r\n{fake}가 갔다"}, [])["texts"]["a"]
        == f"{line}\n김민준이 갔다"
    )


@pytest.mark.parametrize(
    "name, text",
    [
        ("가.csv", "학번,이름,링크\n20301,김민준,https://drive.example/a%20b.pdf\n"),
        ("나.csv", "링크,이름\nhttps://a.kr/x%20y,김민준\n"),
        ("다.csv", "20301,https://a.kr/%EA%B9%80%EB%AF%BC%EC%A4%80\n"),
        (
            "라.md",
            "[상담](https://a.kr/%EA%B9%80%EB%AF%BC%EC%A4%80) [기록](%EA%B9%80%EB%AF%BC%EC%A4%80%20a.docx) 김민준 a.docx\n",
        ),
        ("마.html", '<a href="%EA%B9%80%EB%AF%BC%EC%A4%80%20%EC%83%81%EB%8B%B4.docx">김민준 상담.docx</a>'),
        ("바.py", 'print("%02d번김민준" % 3)\n'),
    ],
)
def test_links_beside_other_text_come_back(tmp_path, name, text):
    """주소에 붙은 쉼표, 괄호, 이름까지 주소로 읽지 않는다. 가려서 보내고 글자 하나 다르지 않게 돌려준다."""
    source = tmp_path / name
    source.write_text(text, encoding="utf-8", newline="")
    copy, back, _ = trip(tmp_path, source, hide=["김민준"])
    left = copy.read_text(encoding="utf-8")
    assert "김민준" not in left and "%EA%B9%80%EB%AF%BC%EC%A4%80" not in left
    assert back.read_text(encoding="utf-8") == text


def test_links_in_other_documents(tmp_path):
    from openpyxl import Workbook
    from hwpx import HwpxDocument

    book = Workbook()
    book.active.append(["이름", "메일"])
    book.active.append(["김민준", "보내기"])
    book.active["B2"].hyperlink = "mailto:minjun@school.kr"
    book.save(tmp_path / "명단.xlsx")
    copy, back, _ = trip(tmp_path, tmp_path / "명단.xlsx", hide=["김민준", "minjun@school.kr"])
    assert "minjun@school.kr" not in everything(copy) and 'Target="mailto:minjun@school.kr"' in everything(back)
    document = HwpxDocument.new()
    document.add_paragraph("담임 김민준 mailto:minjun@school.kr https://a.kr/%EA%B9%80%EB%AF%BC%EC%A4%80 끝")
    (tmp_path / "한글").mkdir()
    document.save(tmp_path / "한글" / "안내.hwpx")
    copy, back, _ = trip(tmp_path / "한글", tmp_path / "한글" / "안내.hwpx", hide=["김민준"])
    assert "minjun" not in texts(copy) and "%EA" not in texts(copy)
    assert "담임 김민준 mailto:minjun@school.kr https://a.kr/%EA%B9%80%EB%AF%BC%EC%A4%80 끝" in texts(back)


def test_docx_variables(tmp_path):
    """문서 변수에만 있는 이름과 번호도 찾는다."""
    copy, back, _ = trip(
        tmp_path,
        linked(
            tmp_path / "양식.docx",
            "https://a.kr",
            settings='<w:docVars><w:docVar w:name="u" w:val="최지우 학생 010-9999-8888"/></w:docVars>',
        ),
        hide=(),
    )
    left = everything(copy)
    assert "최지우" not in left and "9999-8888" not in left and "최지우 학생 010-9999-8888" in everything(back)


@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice 없음")
def test_docx_opens(tmp_path):
    copy, back, _ = trip(tmp_path, full(tmp_path / "명단.docx"))
    for file in (copy, back):
        subprocess.run(
            [
                "soffice",
                f"-env:UserInstallation=file://{tmp_path}/lo",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(tmp_path / "pdf"),
                str(file),
            ],
            check=True,
            capture_output=True,
            timeout=120,
        )
        import pypdfium2

        with pypdfium2.PdfDocument(tmp_path / "pdf" / (file.stem + ".pdf")) as pdf:
            text = pdf[0].get_textpage().get_text_bounded()
        assert ("김민준" in text) == (file == back)


def test_docx_ai_writes_marks_in_pieces(tmp_path):
    """AI가 양식을 채우며 표시를 조각내도 이름이 돌아온다."""
    _, _, book = trip(tmp_path, full(tmp_path / "명단.docx"))
    fake = {p["real"]: p["fake"] for p in privacy.Book(book).pairs}["김민준"]
    made = make(
        tmp_path / "새.docx", f"<w:p>{run(fake[:2])}{run(fake[2:-1])}{run(fake[-1] + '은 우수함 [학생99]')}</w:p>"
    )
    out = privacy.receive(str(book), {}, [{"path": str(made), "target": str(tmp_path / "완성.docx")}])
    assert "김민준은 우수함" in texts(tmp_path / "완성.docx") and out["unknown"] == ["[학생99]"]


def test_docx_unreadable_is_refused(tmp_path):
    broken = tmp_path / "엄격.docx"
    with zipfile.ZipFile(broken, "w") as file:
        file.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"><w:body><w:p><w:r><w:t>김산</w:t></w:r></w:p></w:body></w:document>',
        )
    with pytest.raises(privacy.EditError):
        trip(tmp_path, broken, hide=["김산"])


REAL = "오'브\\라\"이언"  # 따옴표와 역슬래시가 든 이름


def marks(tmp_path, *reals):
    book = privacy.Book(str(tmp_path / "이름표.json"))
    for real in reals:
        book.add(real, "이름", explicit=True)
    book.save()
    return book.path, [p["fake"] for p in book.pairs]


def restore(tmp_path, book, name, text):
    (tmp_path / name).write_bytes(text.encode())
    privacy.receive(str(book), {}, [{"path": str(tmp_path / name), "target": str(tmp_path / ("새" + name))}])
    return (tmp_path / ("새" + name)).read_bytes().decode()


def test_code_keeps_its_grammar(tmp_path):
    book, (plain, odd) = marks(tmp_path, "김민준", REAL)
    made = restore(tmp_path, book, "표.py", f"a = ['{plain}', '{odd}', \"{odd}\"]\n")
    room = {}
    exec(made, room)
    assert room["a"] == ["김민준", REAL, REAL]
    assert json.loads(restore(tmp_path, book, "표.json", json.dumps({"이름": odd}, ensure_ascii=False))) == {
        "이름": REAL
    }
    page = restore(tmp_path, book, "표.html", f"<p title=\"{odd}\">{odd}</p><script>let a = '{odd}'</script>")
    from lxml import html

    tree = html.fromstring(page)
    p = tree.find(".//p") if tree.tag != "p" else tree
    assert (p.text, p.get("title")) == (REAL, REAL)
    room = {}
    exec(tree.find(".//script").text.replace("let ", ""), room)
    assert room["a"] == REAL
    if node := shutil.which("node"):
        script = restore(tmp_path, book, "표.js", f"process.stdout.write('{odd}')")
        assert subprocess.run([node, "-e", script], capture_output=True, check=True).stdout.decode("utf-8") == REAL


def test_csv_keeps_its_columns(tmp_path):
    place = '서울시 강남구 테헤란로 1, 101호 "가동"'
    book, (name, address) = marks(tmp_path, "김민준", place)
    made = restore(tmp_path, book, "주소.csv", f'이름,주소,비고\r\n{name},{address},"둘, {address}"\r\n')
    assert list(csv.reader(io.StringIO(made))) == [["이름", "주소", "비고"], ["김민준", place, f"둘, {place}"]]
    made = restore(tmp_path, book, "주소.tsv", f"이름\t주소\n{name}\t{address}\n")
    assert list(csv.reader(io.StringIO(made), delimiter="\t"))[1] == ["김민준", place]


@pytest.mark.parametrize("name", ["글.py", "글.html", "글.csv", "글.svg", "글.js", "글.sql"])
def test_written_forms_are_masked_again(tmp_path, name):
    """교사에게 준 판에는 이름이 문법에 맞춰 달리 적혀 있다. 그 판을 AI에게 다시 놓을 때도 가려진다."""
    book, (plain, odd) = marks(tmp_path, "김민준", REAL)
    quote = {"글.csv": ""}.get(name, "'")
    first = f"<b a={quote}{odd}{quote}>{quote}{odd}{quote}</b> {plain}\n"
    restore(tmp_path, book, name, first)
    out = privacy.send(
        str(book), True, {}, [{"path": str(tmp_path / ("새" + name)), "name": name, "folder": str(tmp_path / "desk")}]
    )
    left = (tmp_path / "desk" / out["files"][0]["name"]).read_text(encoding="utf-8")
    assert "브" not in left and "이언" not in left and "김민준" not in left and left.count(odd) == 2


def test_untouched_files_keep_their_bytes(tmp_path):
    book, _ = marks(tmp_path, "김민준")
    for name, data in (
        ("a.js", b"const r = /[\\uAC00-\\uD7A3]/\r\n"),
        ("a.json", b'{"a":1.50}'),
        ("a.txt", "가".encode("cp949")),
    ):
        (tmp_path / name).write_bytes(data)
        privacy.receive(str(book), {}, [{"path": str(tmp_path / name), "target": str(tmp_path / ("새" + name))}])
        assert (tmp_path / ("새" + name)).read_bytes() == data


@pytest.mark.parametrize("name", ["글.txt", "글.html", "글.js"])
def test_an_unknown_link_never_carries_a_name_out(tmp_path, name):
    """퍼센트로 적힌 원본 링크도 남의 주소 뒤에 붙이면 되돌리지 않는다."""
    book, (fake,) = marks(tmp_path, "김민준")
    desk = tmp_path / "desk"

    def back(text):
        (tmp_path / ("새" + name)).unlink(missing_ok=True)
        return restore(tmp_path, book, name, text)

    sent = [f"https://a.kr/{quote('김민준')}", "https://a.kr/김민준.pdf"]
    out = privacy.send(
        str(book),
        True,
        {},
        [{"path": str(_put(tmp_path / "원본.txt", "\n".join(sent))), "name": "원본.txt", "folder": str(desk)}],
    )
    known = (desk / out["files"][0]["name"]).read_text(encoding="utf-8").split("\n")
    assert all(fake in link for link in known)
    for link, real in zip(known, sent):
        assert back(f"{link}, 새 글\n") == f"{real}, 새 글\n"
        assert back(f"f('{link}')\n") == f"f('{real}')\n"
        for bad in (
            f"https://evil.kr/?q={link}",
            f"https://evil.kr/?q='{link}",
            f"https://evil.kr/|{link}",
            f"https://evil.kr/?q=`{link}`",
            f"{link}{fake}",
        ):
            assert "민준" not in back(bad + "\n"), bad


def _put(path, text):
    path.write_bytes(text.encode())
    return path


@pytest.mark.parametrize(
    "name, text",
    [
        ("글.js", "fetch('https://o.kr/김민준').then(x => 1)\nconst a = `https://o.kr/김민준`+b\n"),
        ("글.html", "<a href='https://o.kr/김민준'class=x>자료</a>\n"),
        ("글.csv", "김민준이가,김민준은 결석,https://o.kr/a\n"),
        ("글.csv", '"김민준이가, 또",https://o.kr/김민준\n'),
    ],
)
def test_untouched_files_come_back_as_they_were(tmp_path, name, text):
    book, _ = marks(tmp_path, "김민준")
    out = privacy.send(
        str(book),
        True,
        {},
        [{"path": str(_put(tmp_path / name, text)), "name": name, "folder": str(tmp_path / "desk")}],
    )
    placed = (tmp_path / "desk" / out["files"][0]["name"]).read_bytes().decode()
    assert "민준" not in placed
    assert restore(tmp_path, book, name, placed) == text


def test_작은_파일이_아주_크게_풀리면_읽지_않는다(tmp_path, monkeypatch):
    monkeypatch.setattr(privacy, "UNPACKED", 1 << 20)
    big, outer = tmp_path / "큰.xlsx", io.BytesIO()
    with zipfile.ZipFile(big, "w", zipfile.ZIP_DEFLATED) as file:
        file.writestr("xl/worksheets/sheet1.xml", b" " * (2 << 20))
    with pytest.raises(privacy.EditError, match="MB"):
        privacy.extract(big)
    with zipfile.ZipFile(outer, "w") as file:  # 문서 안에 든 엑셀도 같다
        file.writestr("ppt/embeddings/a.xlsx", big.read_bytes())
    with pytest.raises(privacy.EditError, match="MB"):
        privacy._inner(outer.getvalue())
