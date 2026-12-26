"""현장 이미지: 모집공고 등록 창의 '현장 이미지'에 올릴 그림을 고르고 만든다.

업체가 준 실제 사진(site_photos/순위.jpg)이 있으면 그것을 쓰고, 없으면
공사 종류 × 직종 조합마다 1장씩 만든 예상 이미지를 여러 줄이 함께 쓴다.
예상 이미지는 사진으로 오해하지 않도록 단순한 그림(일러스트)으로 그리고,
아래쪽 띠에 실제 현장이 아니라고 적는다. 회사 이름·현장 이름·얼굴·간판은 그리지 않는다.

지금은 이미지 생성 도구 없이 Pillow로 직접 그린다. 나중에 도구로 만든 그림이 생기면
assets/site_images/ 에 같은 파일 이름으로 바꿔 넣으면 된다(있는 파일은 다시 그리지 않는다).
"""
import os
import re
import zipfile
from collections import namedtuple
from pathlib import Path

try:
    from PIL import Image, ImageDraw, ImageFont, ImageOps
except ImportError:  # Pillow가 없어도 엑셀은 만들어져야 한다
    Image = None

from . import config

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets" / "site_images"
PHOTOS = ROOT / "site_photos"

PHOTO, AI, NONE = "업체 사진", "AI 예상 이미지", "없음"
KINDS = [PHOTO, AI, NONE]
BAND_TEXT = "예상 이미지 · 실제 현장이 아닙니다"
DEFAULT_SITE, DEFAULT_TRADE = "기타공사", "보통인부"

# name: 등록 창에 올릴 파일 이름, kind: 이미지 종류, site: 공사 종류, trade: 직종,
# path: 원본 파일, thumb: 엑셀에 넣을 축소본 파일
Picture = namedtuple("Picture", "name kind site trade path thumb")

W, H = config.SITE_IMAGE_SIZE
BAND = 90  # 아래쪽 표시 띠의 높이
FLOOR = H - BAND  # 그림이 끝나는 높이
GROUND = 560  # 바깥 장면에서 땅이 시작하는 높이
K = 1.12  # 작업자 크기

_FONTS = (
    "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf",
    "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "C:/Windows/Fonts/malgunbd.ttf",
    "C:/Windows/Fonts/malgun.ttf",
    "/System/Library/Fonts/AppleSDGothicNeo.ttc",
    "/System/Library/Fonts/Supplemental/AppleGothic.ttf",
)
_BAD = re.compile(r'[\\/:*?"<>|_\s]+')

# 공사 종류에 들어 있는 말로 배경을 고른다. 위에서부터 처음 맞는 것을 쓴다.
_SCENES = (
    ("포장", "paving"), ("전기", "electric"), ("정보통신", "telecom"), ("통신", "telecom"),
    ("소방", "fire"), ("조경", "landscape"), ("산업환경", "plant"), ("환경", "plant"),
    ("기계", "pipe"), ("상하수도", "pipe"), ("설비", "pipe"),
    ("건축", "building"), ("철근콘크리트", "building"), ("토목", "earth"), ("토공", "earth"),
)


def font_path():
    """표시 띠에 쓸 한글 글꼴. 환경변수 SITE_IMAGE_FONT가 먼저다. 없으면 None."""
    for path in (os.environ.get("SITE_IMAGE_FONT"),) + _FONTS:
        if path and Path(path).is_file():
            return path
    return None


def combo(kind_text, trades_text):
    """'공종·업종' 글과 '직종(추정)' 글에서 (공사 종류, 직종)을 고른다. 직종은 첫 번째 이름이다."""
    site = _BAD.sub("", str(kind_text or "").split("/")[0]) or DEFAULT_SITE
    trade = str(trades_text or "").split(",")[0].strip() or DEFAULT_TRADE
    return site, _BAD.sub("", trade) or DEFAULT_TRADE


def file_name(site, trade):
    return f"{site}_{trade}.jpg"


def scene_of(site):
    for word, scene in _SCENES:
        if word in site:
            return scene
    return "general"


# ---------------------------------------------------------------- 그리기 도구

class _Pen:
    """좌표를 1200×800 기준으로 받아 큰 그림(scale배)에 그린다. 줄여서 저장하면 선이 매끄럽다."""

    def __init__(self, img, scale):
        self.d = ImageDraw.Draw(img)
        self.s = scale

    def _box(self, x0, y0, x1, y1):
        s = self.s
        return [min(x0, x1) * s, min(y0, y1) * s, max(x0, x1) * s, max(y0, y1) * s]

    def _opts(self, fill, outline, width):
        opts = {"fill": fill}
        if outline:
            opts.update(outline=outline, width=max(1, int(width * self.s)))
        return opts

    def rect(self, x0, y0, x1, y1, fill=None, outline=None, width=2, radius=0):
        box = self._box(x0, y0, x1, y1)
        opts = self._opts(fill, outline, width)
        limit = min(box[2] - box[0], box[3] - box[1]) / 2
        r = min(radius * self.s, limit)
        if r >= 1:
            self.d.rounded_rectangle(box, radius=r, **opts)
        else:
            self.d.rectangle(box, **opts)

    def oval(self, x0, y0, x1, y1, fill=None, outline=None, width=2):
        self.d.ellipse(self._box(x0, y0, x1, y1), **self._opts(fill, outline, width))

    def poly(self, points, fill):
        self.d.polygon([(x * self.s, y * self.s) for x, y in points], fill=fill)

    def line(self, points, fill, width=4):
        self.d.line(
            [(x * self.s, y * self.s) for x, y in points],
            fill=fill, width=max(1, int(width * self.s)), joint="curve",
        )


def _outdoor(p, ground):
    p.rect(0, 0, W, GROUND, fill="#DCE9F2")
    for x, y in ((170, 120), (840, 84)):
        p.oval(x, y, x + 170, y + 46, fill="#F4F8FB")
        p.oval(x + 46, y - 26, x + 132, y + 30, fill="#F4F8FB")
    p.rect(0, GROUND, W, H, fill=ground)


def _indoor(p, wall, floor):
    p.rect(0, 0, W, 520, fill=wall)
    p.rect(0, 520, W, H, fill=floor)
    p.rect(0, 512, W, 524, fill="#9D998F")


# ---------------------------------------------------------------- 배경 (공사 종류)

def _earth(p):
    _outdoor(p, "#BFA98A")
    p.poly([(0, 440), (230, 370), (480, 425), (760, 360), (1200, 430), (1200, 560), (0, 560)], "#B7C9B0")
    p.poly([(0, 600), (470, 560), (640, 560), (250, 800), (0, 800)], "#9CC3D5")
    p.rect(600, 452, 1200, 470, fill="#AEB4BA")
    for i in range(6):
        x = 600 + i * 100
        p.rect(x, 470, x + 96, 560, fill="#C8CCD0", outline="#A9AEB3", width=2)
    p.poly([(620, 640), (760, 590), (900, 612), (980, 660), (700, 680)], "#A8906E")
    # 굴착기
    p.rect(880, 372, 1010, 436, fill="#E2B23A", radius=8)
    p.rect(912, 338, 980, 380, fill="#E2B23A", radius=6)
    p.rect(922, 346, 970, 374, fill="#CFE3EE")
    p.rect(866, 434, 1026, 456, fill="#4A4F55", radius=10)
    p.line([(890, 384), (820, 296), (760, 372)], "#C9982B", 12)
    p.poly([(748, 364), (776, 372), (764, 404), (740, 394)], "#4A4F55")


def _building(p):
    _outdoor(p, "#C4C0B8")
    for c in range(6):
        x = 470 + c * 110
        p.rect(x, 160, x + 18, 560, fill="#B9BEC4")
    for f in range(5):
        y = 520 - f * 90
        p.rect(460, y, 1040, y + 14, fill="#A7ADB3")
    for f in range(1, 5):  # 층마다 안전 난간
        y = 520 - f * 90
        p.line([(460, y - 30), (1040, y - 30)], "#E0A030", 3)
        for x in range(460, 1041, 58):
            p.line([(x, y - 30), (x, y)], "#E0A030", 3)
    for x in (366, 436):  # 비계
        p.line([(x, 170), (x, 560)], "#7C8792", 5)
    for y in range(200, 561, 72):
        p.line([(366, y), (436, y)], "#7C8792", 5)
    for y in range(200, 489, 144):
        p.line([(366, y), (436, y + 72)], "#98A2AC", 3)
    p.line([(1120, 560), (1120, 90)], "#D9A12E", 10)  # 타워크레인
    p.line([(980, 100), (1190, 100)], "#D9A12E", 8)
    p.line([(1020, 100), (1020, 196)], "#555B61", 2)
    p.rect(1010, 196, 1030, 212, fill="#555B61")


def _paving(p):
    _outdoor(p, "#B9C4A6")
    p.poly([(0, 440), (300, 388), (700, 426), (1200, 376), (1200, 560), (0, 560)], "#A9BFA3")
    p.poly([(420, 560), (760, 560), (1200, 760), (1200, 800), (0, 800), (0, 760)], "#74797F")
    p.poly([(590, 560), (760, 560), (1200, 760), (1200, 800), (640, 800)], "#3F4347")
    # 롤러
    p.rect(820, 452, 950, 524, fill="#E0A63A", radius=8)
    p.rect(852, 410, 926, 458, fill="#E0A63A", radius=6)
    p.rect(860, 418, 918, 450, fill="#CFE3EE")
    p.oval(796, 500, 872, 576, fill="#555B61")
    p.oval(910, 500, 986, 576, fill="#555B61")
    for x, y in ((130, 700), (250, 650)):  # 라바콘
        p.poly([(x, y), (x + 14, y - 46), (x + 28, y)], "#E8672C")
        p.rect(x - 6, y, x + 34, y + 8, fill="#E8672C")


def _electric(p):
    _indoor(p, "#E3E1DA", "#B8B4AB")
    p.rect(0, 40, W, 64, fill="#8D949B")
    for x in (820, 870, 920, 970):
        p.line([(x, 170), (x, 64)], "#7C8792", 9)
    p.rect(780, 170, 1010, 480, fill="#9AA3AB", outline="#7C8792", width=4, radius=6)
    p.line([(895, 176), (895, 474)], "#7C8792", 4)
    p.rect(872, 310, 884, 350, fill="#4A4F55")
    p.rect(906, 310, 918, 350, fill="#4A4F55")
    for i, color in enumerate(("#C0564B", "#D9A12E", "#5BA36B")):
        p.oval(800 + i * 26, 190, 816 + i * 26, 206, fill=color)
    p.line([(1010, 420), (1100, 420), (1100, 516)], "#7C8792", 9)


def _telecom(p):
    p.rect(0, 0, W, H, fill="#E6E4DE")
    p.poly([(0, 0), (420, 90), (420, 470), (0, 620)], "#D5D2CA")
    p.poly([(1200, 0), (780, 90), (780, 470), (1200, 620)], "#D5D2CA")
    p.rect(420, 90, 780, 470, fill="#EDEBE6")
    p.rect(560, 250, 640, 470, fill="#C9C5BC")
    p.poly([(0, 620), (420, 470), (780, 470), (1200, 620), (1200, 800), (0, 800)], "#BDB9B0")
    p.poly([(0, 40), (420, 120), (420, 142), (0, 84)], "#8D949B")  # 케이블 트레이
    p.poly([(1200, 40), (780, 120), (780, 142), (1200, 84)], "#8D949B")
    for i in range(7):
        x = i * 60
        top = 40 + x * 80 / 420
        p.line([(x, top), (x, top + 40)], "#6B7680", 4)
        p.line([(1200 - x, top), (1200 - x, top + 40)], "#6B7680", 4)
    p.line([(0, 56), (420, 128)], "#3E7CB1", 5)
    p.line([(0, 68), (420, 134)], "#E08A2E", 5)
    p.line([(1200, 56), (780, 128)], "#5BA36B", 5)


def _pipe(p):
    _indoor(p, "#DEDFDD", "#B4B5B1")
    for x in (180, 560, 1100):
        p.rect(x, 330, x + 16, 520, fill="#8D949B")
    for y, color, light in ((150, "#6F9DB5", "#8FB6CA"), (260, "#7FA98F", "#9CC2AA")):
        p.rect(0, y, W, y + 70, fill=color)
        p.rect(0, y + 8, W, y + 20, fill=light)
        for x in (260, 640, 1010):
            p.rect(x, y - 12, x + 22, y + 82, fill="#55616D", radius=3)
    p.rect(900, 330, 960, 520, fill="#6F9DB5")
    p.rect(888, 400, 972, 420, fill="#55616D")
    p.oval(1040, 356, 1110, 426, outline="#C0564B", width=8)
    p.line([(1075, 356), (1075, 426)], "#C0564B", 6)
    p.line([(1040, 391), (1110, 391)], "#C0564B", 6)


def _plant(p):
    _outdoor(p, "#C2BDB2")
    p.rect(1030, 390, 1190, 560, fill="#C9CED3")
    p.rect(720, 262, 990, 560, fill="#B9C2C9")
    p.oval(720, 234, 990, 292, fill="#CBD3D9")
    for y in (350, 440):
        p.line([(720, y), (990, y)], "#A3ADB5", 4)
    p.line([(952, 270), (952, 560)], "#7C8792", 4)
    p.line([(972, 270), (972, 560)], "#7C8792", 4)
    for y in range(290, 560, 30):
        p.line([(952, y), (972, y)], "#7C8792", 3)
    p.oval(560, 560, 1160, 690, fill="#AEB7BE")  # 침전지
    p.oval(586, 574, 1134, 676, fill="#9CC3D5")
    p.rect(560, 616, 1160, 630, fill="#8D949B")
    p.line([(560, 590), (1160, 590)], "#E0A030", 4)
    for x in range(560, 1161, 60):
        p.line([(x, 590), (x, 616)], "#E0A030", 4)


def _fire(p):
    _indoor(p, "#D6D3CC", "#B1ADA4")
    p.rect(0, 0, W, 70, fill="#BFBBB3")
    for x in range(60, W, 150):
        p.rect(x, 200, x + 10, 516, fill="#C4C0B8")
    p.rect(820, 230, 1060, 420, fill="#DCE9F2", outline="#A9A59C", width=6)
    p.rect(0, 110, W, 128, fill="#C0453B")
    for x in range(120, W, 240):
        p.line([(x, 128), (x, 178)], "#C0453B", 8)
        p.rect(x - 10, 176, x + 10, 186, fill="#8D949B")
        p.poly([(x - 14, 198), (x + 14, 198), (x, 186)], "#8D949B")


def _landscape(p):
    _outdoor(p, "#A9C79A")
    p.poly([(0, 470), (300, 424), (640, 462), (1200, 404), (1200, 560), (0, 560)], "#9DBB94")
    p.poly([(700, 560), (860, 560), (1200, 740), (1200, 800), (840, 800)], "#D9CDB4")
    for x, h in ((640, 150), (820, 170), (1000, 140), (1120, 160)):
        p.line([(x - 34, 560), (x - 6, 560 - h * 0.6)], "#C9A66B", 4)
        p.line([(x + 34, 560), (x + 6, 560 - h * 0.6)], "#C9A66B", 4)
        p.line([(x, 560), (x, 560 - h)], "#7A5632", 8)
        p.oval(x - 44, 560 - h - 60, x + 44, 560 - h + 24, fill="#6FA86B")
    for x in (60, 150, 240):
        p.oval(x, 528, x + 96, 582, fill="#7FB07A")


def _general(p):
    _outdoor(p, "#C6BEAF")
    p.line([(1040, 470), (1040, 120)], "#D9A12E", 8)
    p.line([(920, 130), (1130, 130)], "#D9A12E", 6)
    p.rect(120, 330, 300, 470, fill="#C9CED3")
    p.rect(330, 280, 470, 470, fill="#BFC6CC")
    p.rect(0, 440, W, 560, fill="#E7E9EA")  # 가설 울타리
    p.rect(0, 540, W, 560, fill="#E0A030")
    for x in range(0, W, 120):
        p.rect(x, 430, x + 8, 560, fill="#9AA3AB")
    p.rect(840, 596, 1070, 646, fill="#B98A4E")
    p.rect(864, 562, 1046, 598, fill="#C9A66B")


_SCENE_DRAW = {
    "earth": _earth, "building": _building, "paving": _paving, "electric": _electric,
    "telecom": _telecom, "pipe": _pipe, "plant": _plant, "fire": _fire,
    "landscape": _landscape, "general": _general,
}


# ---------------------------------------------------------------- 작업자와 직종

def _worker(p, cx, foot, left=(-64, -150), right=(64, -150), mask=False, harness=False):
    """뒤에서 본 작업자. 안전모, 안전조끼, 안전화를 갖춘다. 얼굴은 보이지 않는다.

    left, right는 손의 위치(발 가운데 기준). 두 손의 실제 좌표를 돌려준다.
    """
    def X(dx):
        return cx + dx * K

    def Y(dy):
        return foot + dy * K

    hands = [(X(left[0]), Y(left[1])), (X(right[0]), Y(right[1]))]
    p.rect(X(-34), Y(-140), X(-6), Y(-12), fill="#34495E")
    p.rect(X(6), Y(-140), X(34), Y(-12), fill="#34495E")
    p.rect(X(-42), Y(-18), X(-2), Y(0), fill="#2B2B2B", radius=5)  # 안전화
    p.rect(X(2), Y(-18), X(42), Y(0), fill="#2B2B2B", radius=5)
    for shoulder, hand in ((-44, hands[0]), (44, hands[1])):
        p.line([(X(shoulder), Y(-236)), hand], "#5D7389", 22 * K)
        p.oval(hand[0] - 13, hand[1] - 13, hand[0] + 13, hand[1] + 13, fill="#EDE6D6")  # 장갑
    p.rect(X(-48), Y(-250), X(48), Y(-132), fill="#F28C28", radius=12)  # 안전조끼
    p.rect(X(-48), Y(-192), X(48), Y(-178), fill="#F4F1C9")
    p.rect(X(-48), Y(-160), X(48), Y(-148), fill="#F4F1C9")
    p.rect(X(-30), Y(-250), X(-18), Y(-192), fill="#F4F1C9")
    p.rect(X(18), Y(-250), X(30), Y(-192), fill="#F4F1C9")
    if harness:  # 안전대
        p.line([(X(-40), Y(-246)), (X(40), Y(-138))], "#2F3A45", 7)
        p.line([(X(40), Y(-246)), (X(-40), Y(-138))], "#2F3A45", 7)
        p.rect(X(-48), Y(-140), X(48), Y(-128), fill="#2F3A45")
    p.rect(X(-12), Y(-266), X(12), Y(-246), fill="#D9A77F")
    p.oval(X(-29), Y(-318), X(29), Y(-262), fill="#3B3027")  # 뒤통수
    if mask:  # 용접면
        p.rect(X(-34), Y(-312), X(34), Y(-260), fill="#3A3F45", radius=8)
    p.oval(X(-37), Y(-336), X(37), Y(-280), fill="#F6D54A")  # 안전모
    p.rect(X(-41), Y(-298), X(41), Y(-286), fill="#E3C13A", radius=4)
    return hands


def _star(p, x, y, r, fill):
    points = []
    for i in range(16):
        radius = r if i % 2 == 0 else r * 0.42
        dx, dy = _DIRS[i]
        points.append((x + dx * radius, y + dy * radius))
    p.poly(points, fill)


_DIRS = (
    (0.0, -1.0), (0.383, -0.924), (0.707, -0.707), (0.924, -0.383),
    (1.0, 0.0), (0.924, 0.383), (0.707, 0.707), (0.383, 0.924),
    (0.0, 1.0), (-0.383, 0.924), (-0.707, 0.707), (-0.924, 0.383),
    (-1.0, 0.0), (-0.924, -0.383), (-0.707, -0.707), (-0.383, -0.924),
)


def _labor(p, cx, foot):  # 보통인부: 손수레로 자재를 나른다
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(52, -125), right=(96, -125))
    p.line([(rx, ry), (rx + 70, ry + 40)], "#5B6670", 8)
    p.poly([(rx + 50, ry - 40), (rx + 112, ry - 88), (rx + 172, ry - 72), (rx + 216, ry - 40)], "#C9A66B")
    p.poly([(rx + 30, ry - 40), (rx + 232, ry - 40), (rx + 196, ry + 46), (rx + 60, ry + 46)], "#7E8F7A")
    p.line([(rx + 82, ry + 46), (rx + 72, foot)], "#5B6670", 7)
    p.line([(rx + 176, ry + 46), (rx + 182, foot - 30)], "#5B6670", 7)
    p.oval(rx + 150, foot - 62, rx + 212, foot, fill="#3C4248")
    p.oval(rx + 170, foot - 42, rx + 192, foot - 20, fill="#9AA3AB")


def _formwork(p, cx, foot):  # 형틀목공: 합판 거푸집을 세운다
    px = cx + 130
    p.line([(px + 250, foot - 200), (px + 340, foot - 8)], "#8A939B", 8)
    p.rect(px, foot - 300, px + 250, foot - 8, fill="#D9B470", outline="#B48D4A", width=4)
    for i in range(1, 4):
        p.line([(px + i * 62, foot - 300), (px + i * 62, foot - 8)], "#B48D4A", 5)
    for y in (foot - 232, foot - 122):
        p.rect(px - 14, y, px + 264, y + 16, fill="#A67C3D")
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(40, -170), right=(100, -215))
    p.line([(rx, ry), (rx + 18, ry - 48)], "#7A5632", 7)
    p.rect(rx + 2, ry - 64, rx + 42, ry - 46, fill="#555B61", radius=2)


def _rebar(p, cx, foot):  # 철근공: 철근을 엮는다
    px = cx + 120
    for i in range(9):
        p.line([(px + i * 32, foot - 290), (px + i * 32, foot - 6)], "#8A5A44", 6)
    for j in range(7):
        y = foot - 270 + j * 42
        p.line([(px - 14, y), (px + 270, y)], "#9B6A52", 5)
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(48, -150), right=(104, -186))
    p.line([(rx, ry), (rx + 24, ry - 10)], "#4A4F55", 6)


def _plaster(p, cx, foot):  # 미장공: 흙손으로 벽을 바른다
    px = cx + 125
    p.rect(px, foot - 330, px + 300, foot - 8, fill="#A9A49A")
    p.poly([(px, foot - 330), (px + 176, foot - 330), (px + 132, foot - 8), (px, foot - 8)], "#D8D4CA")
    (lx, ly), (rx, ry) = _worker(p, cx, foot, left=(46, -140), right=(108, -225))
    p.rect(lx - 30, ly - 12, lx + 30, ly - 4, fill="#8D949B")
    p.line([(rx, ry), (rx + 14, ry - 24)], "#7A5632", 7)
    p.rect(rx - 6, ry - 36, rx + 48, ry - 24, fill="#C9CFD4")


def _pave(p, cx, foot):  # 포장공: 아스팔트를 고른다
    p.oval(cx + 60, foot - 52, cx + 440, foot + 6, fill="#2F3337")
    (lx, ly), (_, _) = _worker(p, cx, foot, left=(40, -176), right=(86, -140))
    p.line([(lx, ly), (cx + 300, foot - 24)], "#B98A4E", 8)
    p.line([(cx + 270, foot - 46), (cx + 330, foot - 4)], "#555B61", 9)


def _pipe_run(p, cx, foot, color, light):
    px = cx + 90
    for x in (px + 40, px + 262):
        p.rect(x, foot - 140, x + 18, foot - 4, fill="#7C8792")
    p.rect(px, foot - 196, px + 330, foot - 136, fill=color, radius=10)
    p.rect(px + 8, foot - 188, px + 322, foot - 176, fill=light)
    p.rect(px + 150, foot - 212, px + 172, foot - 120, fill="#55616D", radius=4)
    p.rect(px + 176, foot - 212, px + 198, foot - 120, fill="#55616D", radius=4)
    return px


def _plumb(p, cx, foot):  # 배관공: 플랜지를 조인다
    px = _pipe_run(p, cx, foot, "#6F9DB5", "#8FB6CA")
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(50, -150), right=(104, -176))
    p.line([(rx, ry), (px + 172, foot - 206)], "#8D949B", 9)
    p.oval(px + 160, foot - 222, px + 190, foot - 192, fill="#8D949B")


def _weld(p, cx, foot):  # 용접공: 용접면을 쓰고 강관을 잇는다
    px = _pipe_run(p, cx, foot, "#9AA3AB", "#BDC4CA")
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(50, -150), right=(104, -176), mask=True)
    p.line([(rx, ry), (px + 168, foot - 204)], "#4A4F55", 7)
    _star(p, px + 174, foot - 210, 34, "#F6D54A")
    _star(p, px + 174, foot - 210, 16, "#FFFFFF")


def _electrician(p, cx, foot):  # 전기공: 전선관에 케이블을 넣는다
    px = cx + 130
    p.rect(px + 210, foot - 360, px + 226, foot - 80, fill="#9AA3AB")
    p.rect(px + 190, foot - 112, px + 246, foot - 52, fill="#7C8792", radius=4)
    p.oval(px + 10, foot - 130, px + 140, foot, fill="#B98A4E")
    p.oval(px + 40, foot - 100, px + 110, foot - 30, fill="#2F3337")
    p.oval(px + 62, foot - 78, px + 88, foot - 52, fill="#B98A4E")
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(46, -150), right=(104, -190))
    p.line([(px + 75, foot - 120), (rx, ry), (px + 214, foot - 150)], "#2F3337", 6)


def _network(p, cx, foot):  # 통신설비공: 통신 케이블을 정리한다
    px = cx + 140
    p.rect(px + 120, foot - 300, px + 260, foot - 6, fill="#39424C", radius=6)
    for j in range(6):
        y = foot - 282 + j * 44
        p.rect(px + 132, y, px + 248, y + 26, fill="#55616D")
        for i in range(5):
            p.oval(px + 140 + i * 20, y + 9, px + 148 + i * 20, y + 17, fill="#9FD3A8")
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(46, -150), right=(102, -190))
    for i, color in enumerate(("#3E7CB1", "#E08A2E", "#5BA36B", "#B9BEC4")):
        p.line([(rx, ry + i * 5), (px + 80, foot - 250 + i * 14), (px + 128, foot - 262 + i * 40)], color, 5)


def _garden(p, cx, foot):  # 조경공: 나무를 심는다
    px = cx + 180
    p.oval(px - 44, foot - 32, px + 84, foot + 4, fill="#8A6A48")
    p.line([(px - 50, foot - 6), (px + 14, foot - 150)], "#C9A66B", 6)
    p.line([(px + 90, foot - 6), (px + 26, foot - 150)], "#C9A66B", 6)
    p.line([(px + 20, foot - 20), (px + 20, foot - 230)], "#7A5632", 10)
    for dx, dy, r in ((20, -262, 62), (-22, -226, 46), (62, -230, 46)):
        p.oval(px + dx - r, foot + dy - r, px + dx + r, foot + dy + r, fill="#6FA86B")
    (lx, ly), (_, _) = _worker(p, cx, foot, left=(40, -170), right=(84, -140))
    p.line([(lx, ly), (cx + 118, foot - 30)], "#B98A4E", 8)
    p.poly([(cx + 100, foot - 36), (cx + 136, foot - 36), (cx + 126, foot + 2), (cx + 110, foot + 2)], "#8D949B")


def _concrete(p, cx, foot):  # 콘크리트공: 친 콘크리트를 고른다
    p.poly([(cx + 40, foot - 60), (cx + 520, foot - 90), (cx + 600, foot + 6), (cx + 10, foot + 6)], "#B4B9BE")
    p.poly([(cx + 40, foot - 60), (cx + 300, foot - 76), (cx + 330, foot + 6), (cx + 10, foot + 6)], "#D3D7DA")
    (lx, ly), (_, _) = _worker(p, cx, foot, left=(44, -150), right=(92, -130))
    p.line([(lx, ly), (cx + 350, foot - 44)], "#B98A4E", 8)
    p.rect(cx + 296, foot - 54, cx + 424, foot - 38, fill="#8D949B")


def _demolish(p, cx, foot):  # 해체공: 방진막 안에서 벽을 뜯는다
    px = cx + 120
    p.rect(px, foot - 340, px + 300, foot - 6, fill="#D5DCE1")
    for i in range(1, 6):
        p.line([(px + i * 50, foot - 340), (px + i * 50, foot - 6)], "#BAC4CB", 2)
    for j in range(1, 7):
        p.line([(px, foot - 340 + j * 48), (px + 300, foot - 340 + j * 48)], "#BAC4CB", 2)
    p.rect(px - 8, foot - 350, px + 308, foot - 338, fill="#7C8792")
    p.poly(
        [(px + 40, foot - 6), (px + 82, foot - 52), (px + 132, foot - 30), (px + 172, foot - 66), (px + 232, foot - 6)],
        "#A9A49A",
    )
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(44, -160), right=(100, -200))
    p.line([(rx, ry), (rx + 30, ry - 62)], "#7A5632", 8)
    p.rect(rx + 8, ry - 86, rx + 58, ry - 60, fill="#555B61", radius=3)


def _roof(p, cx, foot):  # 지붕&방수공: 난간이 있는 옥상에서 방수제를 바른다
    p.rect(0, foot - 34, W, FLOOR, fill="#B9BEC4")
    p.poly([(cx + 70, foot - 34), (W, foot - 34), (W, FLOOR), (cx + 150, FLOOR)], "#5F8F86")
    for x in range(30, W, 140):  # 안전 난간
        p.line([(x, foot - 200), (x, foot - 30)], "#E0A030", 7)
    p.line([(0, foot - 200), (W, foot - 200)], "#E0A030", 7)
    p.line([(0, foot - 116), (W, foot - 116)], "#E0A030", 5)
    p.line([(cx, foot - 200 * K), (cx - 140, foot - 200)], "#2F3A45", 4)  # 안전대 줄
    (_, _), (rx, ry) = _worker(p, cx, foot, left=(44, -160), right=(90, -136), harness=True)
    p.line([(rx, ry), (cx + 236, foot - 18)], "#8D949B", 7)
    p.rect(cx + 200, foot - 24, cx + 296, foot - 6, fill="#F0EDE4", radius=6)


def _other(p, cx, foot):  # 그 밖의 직종: 공구함을 두고 선다
    _worker(p, cx, foot, left=(-60, -140), right=(64, -140))
    p.rect(cx + 120, foot - 70, cx + 260, foot - 2, fill="#B5473C", radius=6)
    p.rect(cx + 120, foot - 44, cx + 260, foot - 36, fill="#8E352C")
    p.line([(cx + 160, foot - 70), (cx + 160, foot - 92), (cx + 220, foot - 92), (cx + 220, foot - 70)], "#4A4F55", 6)


_TRADE_DRAW = {
    "보통인부": _labor, "조공": _labor, "형틀목공(거푸집)": _formwork, "목수": _formwork,
    "철근공": _rebar, "미장공": _plaster, "포장공": _pave, "배관공": _plumb, "배관용접공": _weld,
    "용접공": _weld, "전기용접공": _weld, "특수용접공": _weld, "전기공": _electrician,
    "케이블포설공": _electrician, "고압전기공": _electrician, "통신설비공": _network,
    "조경공": _garden, "식재공": _garden, "콘크리트공": _concrete, "해체공": _demolish,
    "지붕&방수공": _roof, "소방설비공": _plumb, "상수도공": _plumb, "하수도공": _plumb,
    "관로매설공": _plumb,
}


def draw(site, trade):
    """공사 종류와 직종에 맞는 예상 이미지를 그려 돌려준다. 한글 글꼴이 없으면 None."""
    font_file = font_path()
    if Image is None or font_file is None:
        return None
    scale = 2
    big = Image.new("RGB", (W * scale, H * scale), "#DCE9F2")
    pen = _Pen(big, scale)
    _SCENE_DRAW[scene_of(site)](pen)
    _TRADE_DRAW.get(trade, _other)(pen, 390, FLOOR - 12)
    resample = getattr(Image, "Resampling", Image).LANCZOS
    img = big.resize((W, H), resample)
    d = ImageDraw.Draw(img)
    d.rectangle([0, FLOOR, W, H], fill="#22303C")
    font = ImageFont.truetype(font_file, 38)
    left, top, right, bottom = d.textbbox((0, 0), BAND_TEXT, font=font)
    d.text(
        ((W - (right - left)) / 2 - left, FLOOR + (BAND - (bottom - top)) / 2 - top),
        BAND_TEXT, font=font, fill="#FFFFFF",
    )
    return img


def make(site, trade, path):
    """예상 이미지를 그려 path에 jpg로 저장한다. 만들었으면 True."""
    img = draw(site, trade)
    if img is None:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    for quality in (88, 80, 70, 60):
        img.save(path, "JPEG", quality=quality, optimize=True)
        if path.stat().st_size <= config.SITE_IMAGE_MAX_BYTES:
            break
    return True


def _thumb(src, dst):
    """엑셀에 넣을 축소본을 만든다."""
    if not dst.exists():
        with Image.open(src) as img:
            small = ImageOps.fit(img.convert("RGB"), config.SITE_IMAGE_THUMB)
            small.save(dst, "JPEG", quality=82, optimize=True)
    return dst


def _photo(photo_dir, rank):
    for ext in (".jpg", ".jpeg", ".png"):
        path = photo_dir / f"{rank}{ext}"
        if path.is_file():
            return path
    return None


def prepare(items, tmp, image_dir=None, photo_dir=None):
    """줄마다 쓸 그림을 정한다.

    items는 (순위, '공종·업종' 글, '직종(추정)' 글)의 목록이다.
    돌려주는 것: ({순위: Picture}, [예상 이미지 폴더의 모든 Picture]).
    한글 글꼴이 없어 새 그림을 만들지 못한 줄은 빠진다(엑셀에서 '없음'이 된다).
    """
    if Image is None:
        raise RuntimeError("Pillow가 설치되어 있지 않다")
    image_dir = Path(image_dir or ASSETS)
    photo_dir = Path(photo_dir or PHOTOS)
    tmp = Path(tmp)
    pictures = {}
    failed = set()
    for rank, kind_text, trades_text in items:
        photo = _photo(photo_dir, rank)
        if photo:
            thumb = _thumb(photo, tmp / f"photo_{rank}.jpg")
            pictures[rank] = Picture(photo.name, PHOTO, "", "", photo, thumb)
            continue
        site, trade = combo(kind_text, trades_text)
        name = file_name(site, trade)
        path = image_dir / name
        if not path.exists() and (name in failed or not make(site, trade, path)):
            failed.add(name)
            continue
        pictures[rank] = Picture(name, AI, site, trade, path, _thumb(path, tmp / name))
    gallery = []
    if image_dir.is_dir():
        for path in sorted(image_dir.glob("*.jpg")):
            site, _, trade = path.stem.partition("_")
            gallery.append(Picture(path.name, AI, site, trade, path, _thumb(path, tmp / path.name)))
    if failed:
        print(f"예상 이미지를 만들지 못한 조합 {len(failed)}개(한글 글꼴 없음): {', '.join(sorted(failed))}")
    return pictures, gallery


def write_zip(path, files):
    """등록 창에 올릴 원본을 zip 하나로 묶는다. 같은 내용이면 같은 파일이 되게 시각을 고정한다."""
    seen = {}
    for file in files:
        seen.setdefault(Path(file).name, Path(file))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as archive:
        for name in sorted(seen):
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.external_attr = 0o644 << 16
            archive.writestr(info, seen[name].read_bytes())
    return len(seen)
