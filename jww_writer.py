"""
ezdxf で作った略図を、Jw_cad の .jww 形式で直接保存する。

JWCADで DXF を開いて「名前を付けて保存」する手間を省くためのもの。
対応している図形は、このツールが使っている LINE / CIRCLE / ARC / TEXT のみ。

仕組み:
  - jww_template.jww は、JWCADが実際に保存した .jww から図形を全て除いたもの
    （用紙・縮尺・レイヤ名・色などの設定部分）。これをそのまま先頭に使う。
  - その後ろに図形データを、JWCAD(Ver.8.03a, ファイル形式Ver.700)と同じ形式で書き足す。
  - 座標・文字の大きさは「DXFの値 ÷ 1,000,000」。線色・文字の書式なども含め、
    JWCADでDXFを読み込んで保存したときと同じ値になることを、実ファイルとの比較で確認済み。
"""

import math
import os
import struct
import tempfile

TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jww_template.jww")

# DXF座標 ÷ 1,000,000 = JWWの座標（JWCADのDXF読込と同じ換算）
DXF_TO_JWW_SCALE = 1_000_000

# JWCADがこのツールのDXFを読み込んだときに付ける値（実ファイルから確認したもの）
SCHEMA = 700            # ファイル形式のバージョン（Jw_cad 7.x〜8.x）
PEN_STYLE = 1           # 線種: 実線
LINE_COLOR = 108        # 線・円・円弧の線色
TEXT_COLOR = 2          # 文字の色
FONT_NAME = "ＭＳ ゴシック"

# テンプレート末尾: 図形の件数(WORD=0) + 図形以降のデータ(6バイト, 全て0)
_TEMPLATE_TAIL_LEN = 8


class _JwwBody:
    """図形データ部分を組み立てる（MFCのCArchive形式で直列化する）。"""

    def __init__(self):
        self.buf = bytearray()
        self.count = 0
        self._map_count = 1      # MFCの通し番号（クラス登録・オブジェクトごとに1増える）
        self._class_index = {}   # クラス名 → 番号

    def _pack(self, fmt, *values):
        self.buf += struct.pack(fmt, *values)

    def _object_header(self, class_name):
        index = self._class_index.get(class_name)
        if index is None:
            # 初めて出てくるクラス: 0xFFFF + スキーマ + クラス名
            name = class_name.encode("ascii")
            self._pack("<HHH", 0xFFFF, SCHEMA, len(name))
            self.buf += name
            self._class_index[class_name] = self._map_count
            self._map_count += 1
        elif index < 0x7FFF:
            self._pack("<H", 0x8000 | index)
        else:
            self._pack("<HI", 0x7FFF, 0x80000000 | index)
        self._map_count += 1
        self.count += 1

    def _common(self, color):
        # グループ, 線種, 線色, 線幅, レイヤ, レイヤグループ, フラグ
        self._pack("<IBHHHHH", 0, PEN_STYLE, color, 0, 0, 0, 0)

    def _string(self, text):
        data = text.encode("cp932", errors="replace")
        n = len(data)
        if n < 0xFF:
            self._pack("<B", n)
        elif n < 0xFFFE:
            self._pack("<BH", 0xFF, n)
        else:
            self._pack("<BHI", 0xFF, 0xFFFF, n)
        self.buf += data

    def add_line(self, x1, y1, x2, y2):
        self._object_header("CDataSen")
        self._common(LINE_COLOR)
        self._pack("<4d", x1, y1, x2, y2)

    def add_arc(self, cx, cy, r, start_rad, span_rad, full_circle):
        self._object_header("CDataEnko")
        self._common(LINE_COLOR)
        # 中心X, 中心Y, 半径, 開始角, 円弧角, 傾き, 扁平率, 全円フラグ
        self._pack("<7dI", cx, cy, r, start_rad, span_rad, 0.0, 1.0, 1 if full_circle else 0)

    def add_text(self, x, y, height, text):
        # 文字列の終点 = 始点 + 半角文字数 × (高さ÷2)（全角は半角2文字分）
        width = len(text.encode("cp932", errors="replace")) * height / 2
        self._object_header("CDataMoji")
        self._common(TEXT_COLOR)
        # 始点X,Y, 終点X,Y, 文字種, 幅, 高さ, 間隔, 角度
        self._pack("<4dI4d", x, y, x + width, y, 0, height, height, 0.0, 0.0)
        self._string(FONT_NAME)
        self._string(text)

    def count_bytes(self):
        if self.count < 0xFFFF:
            return struct.pack("<H", self.count)
        return struct.pack("<HI", 0xFFFF, self.count)


def _load_template():
    with open(TEMPLATE_PATH, "rb") as f:
        data = f.read()
    if not data.startswith(b"JwwData.") or data[-_TEMPLATE_TAIL_LEN:] != b"\x00" * _TEMPLATE_TAIL_LEN:
        raise ValueError(f"JWWテンプレートの形式が想定と違います: {TEMPLATE_PATH}")
    return data[:-_TEMPLATE_TAIL_LEN], data[-(_TEMPLATE_TAIL_LEN - 2):]


def build_jww_body(msp):
    """モデル空間の図形をJWWの図形データに変換する。戻り値: (_JwwBody, 対応外で飛ばした図形の種類一覧)"""
    s = DXF_TO_JWW_SCALE
    body = _JwwBody()
    skipped = []
    for e in msp:
        t = e.dxftype()
        if t == "LINE":
            p1, p2 = e.dxf.start, e.dxf.end
            body.add_line(p1.x / s, p1.y / s, p2.x / s, p2.y / s)
        elif t == "CIRCLE":
            c = e.dxf.center
            body.add_arc(c.x / s, c.y / s, e.dxf.radius / s, 0.0, 2 * math.pi, True)
        elif t == "ARC":
            c = e.dxf.center
            start = math.radians(e.dxf.start_angle)
            span = (math.radians(e.dxf.end_angle) - start) % (2 * math.pi)
            body.add_arc(c.x / s, c.y / s, e.dxf.radius / s, start, span, False)
        elif t == "TEXT" and e.dxf.get("rotation", 0) == 0 \
                and e.dxf.get("halign", 0) == 0 and e.dxf.get("valign", 0) == 0:
            # このツールの文字は全て「左下基準・回転なし」
            p = e.dxf.insert
            body.add_text(p.x / s, p.y / s, e.dxf.height / s, e.dxf.text)
        else:
            skipped.append(t)
    return body, skipped


def save_jww(doc, path):
    """ezdxfの図面(doc)を .jww で保存する。戻り値: 対応外で書き出せなかった図形の種類一覧（通常は空）。

    書き込み途中で失敗しても既存ファイルを壊さないよう、一時ファイルに書いてから置き換える。
    """
    header, tail = _load_template()
    body, skipped = build_jww_body(doc.modelspace())

    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(suffix=".tmp", dir=folder)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(header)
            f.write(body.count_bytes())
            f.write(body.buf)
            f.write(tail)
        os.replace(tmp_path, path)
    except BaseException:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise
    return skipped
