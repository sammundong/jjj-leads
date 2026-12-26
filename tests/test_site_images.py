import zipfile
from io import BytesIO

import pytest
from openpyxl import load_workbook
from PIL import Image

from leads import calllist, config, site_images

needs_font = pytest.mark.skipif(site_images.font_path() is None, reason="한글 글꼴이 없다")


@pytest.fixture(autouse=True)
def _image_dirs(tmp_path, monkeypatch):
    monkeypatch.setattr(site_images, "ASSETS", tmp_path / "_assets")
    monkeypatch.setattr(site_images, "PHOTOS", tmp_path / "_photos")


def _lead(corp, kind, trades):
    return {
        "원청": corp, "현장명": f"{corp} 현장", "규모": 1_250_000_000, "날짜": "2026-12-11", "점수": 0.9,
        "발주기관": "부산광역시", "수요기관": "부산광역시 사하구", "지역": "부산", "계약구분": "신규",
        "공종": kind, "착공일": "2026-12-15", "준공일": "2027-12-15", "계약방법": "제한경쟁",
        "직종": trades, "출처": "https://example.com/a", "untyCntrctNo": corp,
    }


def test_combo_uses_work_kind_and_first_trade():
    assert site_images.combo("토목공사 / 토목공사업", "형틀목공(거푸집), 철근공") == ("토목공사", "형틀목공(거푸집)")
    assert site_images.combo("", "") == ("기타공사", "보통인부")
    assert site_images.combo(None, None) == ("기타공사", "보통인부")
    assert site_images.combo("산업·환경 설비공사", "지붕&방수공") == ("산업·환경설비공사", "지붕&방수공")
    assert site_images.file_name("건축공사", "철근공") == "건축공사_철근공.jpg"
    # 파일 이름에서 직종을 다시 읽을 수 있어야 한다(등록 점검의 '이미지 직종 확인').
    name = site_images.file_name(*site_images.combo("a_b/c", "미장공"))
    assert name.count("_") == 1 and name.endswith("_미장공.jpg")


def test_scene_follows_work_kind():
    scenes = {
        "토목공사": "earth", "건축공사": "building", "철근콘크리트공사": "building", "포장공사": "paving",
        "전기공사": "electric", "정보통신공사": "telecom", "기계설비공사": "pipe", "상하수도설비공사": "pipe",
        "산업환경설비공사": "plant", "소방시설공사": "fire", "조경식재공사": "landscape", "기타공사": "general",
    }
    for kind, scene in scenes.items():
        assert site_images.scene_of(kind) == scene


@needs_font
def test_every_scene_and_trade_can_be_drawn(tmp_path):
    kinds = ["토목공사", "건축공사", "포장공사", "전기공사", "정보통신공사", "기계설비공사",
             "산업환경설비공사", "소방시설공사", "조경공사", "기타공사"]
    trades = ["보통인부", "형틀목공(거푸집)", "철근공", "미장공", "포장공", "배관공", "용접공", "전기공",
              "통신설비공", "조경공", "콘크리트공", "해체공", "지붕&방수공", "타일공"]
    for i in range(max(len(kinds), len(trades))):
        kind, trade = kinds[i % len(kinds)], trades[i % len(trades)]
        path = tmp_path / site_images.file_name(kind, trade)
        assert site_images.make(kind, trade, path)
        assert path.stat().st_size <= config.SITE_IMAGE_MAX_BYTES
        with Image.open(path) as img:
            assert img.format == "JPEG" and img.size == (1200, 800)
            rgb = img.convert("RGB")
            # 아래쪽 띠는 어둡고, 그 안에 흰 글자가 있다.
            r, g, b = rgb.getpixel((6, 794))
            assert r < 80 and g < 90 and b < 100
            band = rgb.crop((0, 800 - site_images.BAND, 1200, 800))
            white = sum(1 for px in band.getdata() if min(px) > 200)
            assert white > 800


@needs_font
def test_write_puts_pictures_names_and_zip(tmp_path):
    chosen = [
        _lead("가나건설", "건축공사", "형틀목공, 철근공"),
        _lead("다라건설", "토목공사", "보통인부"),
        _lead("마바건설", "건축공사", "형틀목공"),
        _lead("사아건설", "", ""),
    ]
    summary = calllist.write(tmp_path, "2026-12-14", chosen, chosen)
    assert summary == {"그림 줄": 4, "이미지": 3, "업체 사진": 0}

    wb = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")
    ws = wb[calllist.SHEET_TITLE]
    headers = [c.value for c in ws[2]]
    files = [ws.cell(row=r, column=headers.index("이미지 파일") + 1).value for r in range(3, 7)]
    assert files == [
        "건축공사_형틀목공(거푸집).jpg", "토목공사_보통인부.jpg", "건축공사_형틀목공(거푸집).jpg", "기타공사_보통인부.jpg",
    ]
    kinds = [ws.cell(row=r, column=headers.index("이미지 종류") + 1).value for r in range(3, 7)]
    assert kinds == ["AI 예상 이미지"] * 4
    # 그림은 '현장 이미지' 칸에 줄마다 하나씩, 300×200 축소본이 150×100으로 들어간다.
    col = headers.index("현장 이미지")
    assert sorted(img.anchor._from.row for img in ws._images) == [2, 3, 4, 5]
    assert {img.anchor._from.col for img in ws._images} == {col}
    assert ws.row_dimensions[3].height == config.SITE_IMAGE_ROW_PT
    assert (ws._images[0].width, ws._images[0].height) == config.SITE_IMAGE_THUMB

    gallery = wb[calllist.GALLERY_SHEET]
    assert [gallery.cell(row=r, column=2).value for r in range(2, 5)] == sorted(set(files))
    assert gallery.cell(row=2, column=3).value == "건축공사" and gallery.cell(row=2, column=4).value == "형틀목공(거푸집)"
    assert gallery.cell(row=2, column=5).value == 2
    assert len(gallery._images) == 3

    with zipfile.ZipFile(tmp_path / "images_2026-12-14.zip") as archive:
        assert sorted(archive.namelist()) == sorted(set(files))
        for name in archive.namelist():
            with Image.open(BytesIO(archive.read(name))) as img:
                assert img.format == "JPEG" and img.size == (1200, 800)
    # 만든 그림은 다음에도 쓰게 예상 이미지 폴더에 남는다.
    assert sorted(p.name for p in site_images.ASSETS.glob("*.jpg")) == sorted(set(files))


@needs_font
def test_company_photo_replaces_the_estimate(tmp_path):
    site_images.PHOTOS.mkdir(parents=True)
    Image.new("RGB", (900, 500), "#336699").save(site_images.PHOTOS / "1.png")
    chosen = [_lead("가나건설", "건축공사", "철근공"), _lead("다라건설", "건축공사", "철근공")]
    summary = calllist.write(tmp_path, "2026-12-14", chosen, chosen)
    assert summary["업체 사진"] == 1 and summary["그림 줄"] == 2

    ws = load_workbook(tmp_path / "call_list_2026-12-14.xlsx")[calllist.SHEET_TITLE]
    headers = [c.value for c in ws[2]]
    file_col, kind_col = headers.index("이미지 파일") + 1, headers.index("이미지 종류") + 1
    assert (ws.cell(row=3, column=file_col).value, ws.cell(row=3, column=kind_col).value) == ("1.png", "업체 사진")
    assert ws.cell(row=4, column=kind_col).value == "AI 예상 이미지"
    with zipfile.ZipFile(tmp_path / "images_2026-12-14.zip") as archive:
        assert sorted(archive.namelist()) == ["1.png", "건축공사_철근공.jpg"]


def test_site_photos_are_not_committed():
    ignore = (site_images.ROOT / ".gitignore").read_text(encoding="utf-8").split()
    assert "site_photos/" in ignore
