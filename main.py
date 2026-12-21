"""手術予定表発行の全患者の Excel を、選んだフォルダ（初めはデスクトップ\\症例ファイル）に 001.xls から
連番で保存する（第 3 段階・自動）。

使い方（院内の Windows 端末で、電子カルテを開いた状態で）:
  1. main.exe を起動すると、ウィンドウが開く。保存先を確かめて（変えるときは「参照…」）「開始」を押す。
     選んだ保存先は main.exe と同じフォルダの save_folder.txt に記録し、次回もそこから始める。
     保存先に前回の NNN.xls があれば、消してよいか聞かれる（既定は「いいえ」）
  2. 手術予定表発行ダイアログを手で開く（「手術依頼箋出力」ボタン。先に開いておいてもよい）
  3. 1 行目の位置を測る（このウィンドウをクリックしてから、マウスを 1 行目に置いて Enter）。
     ふだんは毎回測り、settings.json は読みも作りもしない（週ごとにダイアログの大きさが変わるため）。
     main_settings.bat（main.exe --settings）から起動したときだけ、settings.json があれば使い、
     なければ測って記録する（拡大率が変わったら測り直す）
  4. 「自動処理を開始」を押すと、1 行目を選んで一覧の色から行の高さと人数を読み取り、
     1 行目から順に右クリック →「発行プレビュー」→ 保存して Excel を閉じるを人数分繰り返す。
     右クリックは、2 行目で試して使えれば、カーソルを一瞬だけその行へ移して固定し、患者一覧へ右クリックの
     知らせを送って戻す（カーソルを一瞬借りる方法。処理中にマウスやほかの画面を使える）。
     使えなければマウスで右クリックし、マウスを動かすと止まる。一覧を読み取れなければ半自動に切り替える。
  5. 「問診 Web の URL」を入れておくと（問診 Web の一括登録のフォルダと保存先を同じにしておく）、自動処理を
     最後まで終えて 1 件以上保存できたときに、既定のブラウザで「URL?bulk=1」を開き、問診 Web の一括登録を
     確認なしで始めさせる。URL は main.exe と同じフォルダの anamnesis_url.txt に記録する。空なら開かない。
     「保存し終えたら問診 Web で一括登録する」のチェックを外していても開かない（bulk_import.txt に記録する）。
ダイアログに患者一覧が見つからないときは、第 2 段階の半自動（Excel を見張って保存するだけ）に切り替える。

画面には保存したファイル名と件数だけを出し、患者名は出さない。
「中止」（半自動では「終了」）やウィンドウの × は、黒い画面での Ctrl+C と同じ知らせをメインの処理に送る。
"""

from __future__ import annotations

import _thread
import gc
import hashlib
import json
import math
import os
import queue
import re
import signal
import sys
import tempfile
import threading
import time
import traceback
import urllib.parse
import warnings
from pathlib import Path

VERSION = "0.4.1"

TEMPLATE_PATH = r"C:\SSI\Excel\手術\手術依頼箋.xls"
DATA_SHEET = "データ"  # 電子カルテが値を書き込むシート
# 依頼箋シートの麻酔の欄は =IF(データ!B14="","",データ!B14)&"  "&IF(データ!C14="","",データ!C14)
ANESTHESIA_CELLS = ("B14", "C14")
EXCLUDED_ANESTHESIA = "局所麻酔"  # 麻酔の欄がちょうどこれなら保存しない（ほかの文字が付けば残す）
OUTPUT_FOLDER_NAME = "症例ファイル"
POLL_SECONDS = 0.5
STABLE_COUNT = 3  # データシートの内容がこの回数続けて同じなら書き込み完了とみなす
MAX_FAILURES = 10  # 続けて読めなかったらその Excel はあきらめる

# 電子カルテの画面（第 1 段階の調査レポートで確かめた名前）
DIALOG_CLASS = "ThunderRT6FormDC"
DIALOG_TITLE = "手術予定表発行"
GRID_CLASS = "AfxOleControl42"  # 患者一覧（中の行は部品として取れないので座標で右クリックする）
MENU_CLASS = "#32768"
MENU_ITEM = "発行プレビュー"

SETTINGS_NAME = "settings.json"  # 1 行目の位置（main.exe と同じフォルダ）
SETTINGS_VERSION = 2  # 1 は行番号を数えて測っていた形式（測り直す）
SETTINGS_KEYS = ("dpi", "x", "y")
SETTINGS_OPTION = "--settings"  # これを付けて起動したときだけ settings.json を使う（main_settings.bat）
SETTINGS_BAT = "main_settings.bat"
FOLDER_RECORD = "save_folder.txt"  # 選んだ保存先（main.exe と同じフォルダ。--settings がなくても使う）
URL_RECORD = "anamnesis_url.txt"   # 問診 Web の URL（main.exe と同じフォルダ。--settings がなくても使う）
BULK_RECORD = "bulk_import.txt"   # 一括登録のチェック（on / off。main.exe と同じフォルダ。--settings がなくても使う）
BULK_PARAM = "bulk=1"  # 問診 Web をこれ付きで開くと、一括登録を確認なしで始める（medical_intake_web の form_io.js）
ERROR_LOG = "error_log.txt"  # 思わぬエラーの種類と場所（main.exe と同じフォルダ。メッセージは書かない）
GUI_TIMEOUT = 30       # ウィンドウが開くまで待つ秒数
CONFIRM_DELAY_MS = 500  # 「自動処理を開始」を押せるようになるまでの間（Enter の続けての押しで素通りしないように）
MIN_ROW_HEIGHT = 5   # これより低い行は読み間違いとみなす
# 患者一覧の色の読み取り（横一列ごとの「一番多い色」を上から並べて、行・区切り線・下の空きを見分ける）
BORDER_INSET = 3      # 一覧の外枠として読み飛ばす幅（px）
COLOR_SHARE = 0.5     # 横一列のうちこの割合以上を占める色を、その列の色とみなす
MAX_LINE_HEIGHT = 3   # これ以下の高さの色の帯は区切り線とみなす
ROW_TOLERANCE = 2     # 行の始まりの位置のずれの許容（px）
DARK_LEVEL = 200      # 一覧の下の空き（ダークグレー）とみなす明るさの上限（0～255）
GRAY_SPREAD = 16      # 赤・緑・青の差がこれ以下の色を灰色とみなす
ROW_MARGIN = 3       # 一覧の下端からこれより近い位置は右クリックしない
MOVE_ROWS = 3        # マウスがこの行数分より遠くへ動いたら止める（机で少し滑る程度では止めない）
MAX_ROWS = 100       # 念のための上限（一覧は最大 40 人くらい。ダイアログを広げて画面いっぱいでも 70 行ほど）
DIALOG_SETTLE = 2    # ダイアログが出てから一覧が埋まるまで待つ秒数
MENU_TIMEOUT = 5     # 右クリックしてからメニューが出るまで待つ秒数
CLIP_SECONDS = 1     # カーソルを借りる間、カーソルをその場に固定しておく上限の秒数（メニューが出たらすぐ外す）
STILL_SECONDS = 0.3  # カーソルを借りる方法でカーソルが動かされたとき、マウスがこの秒数止まるのを待ってやり直す
MOVE_RETRIES = 20    # カーソルを借りる方法でカーソルが動かされ続けたら、この回数で止める
EXCEL_TIMEOUT = 60   # 発行プレビューを押してから Excel を保存し終えるまで待つ秒数
CLOSE_TIMEOUT = 10   # 保存した Excel の画面が消えるまで待つ秒数

_NUMBERED_RE = re.compile(r"\d{3}\.xls", re.IGNORECASE)

# Excel が取り込み中のときに返すエラー（少し待てば通る）
BUSY_HRESULTS = {-2147418111, -2147417846}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
busy_rejections = 0  # 計測：Excel に取り込み中と断られた回数（起動してからの通算）


def numbered_files(folder):
    """フォルダ内の NNN.xls（数字 3 桁）だけを返す。"""
    return sorted(p for p in Path(folder).iterdir()
                  if p.is_file() and _NUMBERED_RE.fullmatch(p.name))


def file_name(number):
    return f"{number:03d}.xls"


def next_number(folder, start):
    """start 以上で、まだファイルがない番号。"""
    number = start
    while (Path(folder) / file_name(number)).exists():
        number += 1
    return number


def is_target(full_name):
    return str(full_name).lower() == TEMPLATE_PATH.lower()


def is_excluded(b14, c14):
    """麻酔の欄（B14 と C14 を空白 2 つでつないだもの）が局所麻酔だけか。"""
    text = f"{'' if b14 is None else b14}  {'' if c14 is None else c14}"
    return text.strip() == EXCLUDED_ANESTHESIA


def timing_line(items, unit="秒"):
    """[(名前, 値または None[, 後ろに付ける注記]), ...] から計測の表示を 1 行作る（測れなかった区切りは -）。

    値は秒（小数第 1 位まで）か回数（整数のまま）。
    """
    parts = []
    for name, value, *note in items:
        if value is None:
            text = "-"
        elif isinstance(value, int):
            text = str(value)
        else:
            text = f"{value:.1f}"
        parts.append(f"{name} {text}{''.join(note)}")
    return "  [計測] " + " / ".join(parts) + f" {unit}"


def content_hash(values):
    """セルの値（Range.Value の入れ子のタプル）から内容の指紋を作る。"""
    return hashlib.sha256(repr(values).encode("utf-8")).hexdigest()


def update_stability(prev_hash, stable, new_hash, ready):
    """(新しい指紋, 続けて同じだった回数) を返す。Excel が応答できないときは数え直す。"""
    if not ready:
        return new_hash, 0
    if new_hash == prev_hash:
        return new_hash, stable + 1
    return new_hash, 1


def make_settings(point, grid_rect, dpi):
    """1 行目に置いたマウスの位置（画面座標）を、患者一覧の左上からの位置にする。"""
    left, top, right, bottom = grid_rect
    x, y = point
    if not (left <= x < right and top <= y < bottom):
        raise ValueError("マウスが患者一覧の外にありました")
    return {"version": SETTINGS_VERSION, "dpi": dpi, "x": x - left, "y": y - top}


def row_colors(pixels):
    """横一列ごとの「一番多い色」。どの色も COLOR_SHARE に届かない列と外枠の列は None。

    pixels は [行][列] -> (r, g, b)。文字や縦の区切り線、外枠、スクロールバーは少数なので無視される。
    """
    from collections import Counter

    colors = []
    height = len(pixels)
    for y, line in enumerate(pixels):
        inner = line[BORDER_INSET:len(line) - BORDER_INSET]
        if y < BORDER_INSET or y >= height - BORDER_INSET or not inner:
            colors.append(None)
            continue
        color, n = Counter(inner).most_common(1)[0]
        colors.append(color if n >= len(inner) * COLOR_SHARE else None)
    return colors


def color_bands(colors, start, end):
    """colors[start:end] の、同じ色が続く帯 (色, 始まり, 終わり) の並び。"""
    bands = []
    y = start
    while y < end:
        s = y
        while y < end and colors[y] == colors[s]:
            y += 1
        bands.append((colors[s], s, y))
    return bands


def band_edge(colors, y, step, color):
    """y から step（-1 か 1）の向きに見た、color の帯の端の y。

    途中の読めない列（None。文字が多い列など）は、その先も同じ色なら帯に含める。
    """
    edge = i = y
    while 0 <= i + step < len(colors):
        i += step
        if colors[i] == color:
            edge = i
        elif colors[i] is not None:
            break
    return edge


def is_dark_gray(color):
    """一覧の下の空き（ダークグレー）の色か。患者の行の色（白・ピンク・青）は灰色ではない。"""
    return color is not None and max(color) - min(color) <= GRAY_SPREAD and sum(color) / 3 <= DARK_LEVEL


def describe_bands(colors):
    """読み取れなかったときに見せる、上からの色の帯の並び（y・高さ・色）。色の数値だけで患者情報は含まない。"""
    return [f"  y={s:4} 高さ {e - s:3}  {'読めない' if color is None else color}"
            for color, s, e in color_bands(colors, 0, len(colors))]


def analyze_grid(colors, first_y):
    """一覧の列ごとの色から (1 行目の上端, 行の高さ, 人数) を求める。読み取れなければ ValueError。

    first_y は 1 行目（選んで青くなった行）の中の y。1 行目の帯の上端から、区切り線の色で行を分け、
    下の空き（ダークグレー）の手前までを数える。空きは 1 行目より下で一番下にある、行 1 つ分以上の
    高さのダークグレーの帯（その下の横のスクロールバーなどは飛ばす）。行の始まりが等間隔に並ばなければ
    読み違いとみなす。
    """
    n = len(colors)
    y = next((y for y in sorted(range(n), key=lambda y: abs(y - first_y))
              if abs(y - first_y) <= MAX_LINE_HEIGHT and colors[y] is not None), None)
    if y is None:
        raise ValueError("1 行目の色を読み取れませんでした")
    first = colors[y]
    top = band_edge(colors, y, -1, first)
    first_end = band_edge(colors, y, 1, first) + 1

    dark = next((s for color, s, e in reversed(color_bands(colors, first_end, n))
                 if e - s >= MIN_ROW_HEIGHT and is_dark_gray(color)), None)
    if dark is None:
        raise ValueError("一覧の下のダークグレーが見つかりませんでした")
    dark = max(band_edge(colors, dark, -1, colors[dark]), first_end)  # 途中の読めない列の上も含める

    bands = color_bands(colors, first_end, dark)
    lines = [c for c, s, e in bands if c is not None and e - s <= MAX_LINE_HEIGHT]
    line_color = max(set(lines), key=lines.count) if lines else None
    rows = [(top, first_end)]
    start = first_end
    for color, s, e in bands:
        if color == line_color and e - s <= MAX_LINE_HEIGHT:
            rows.append((start, s))
            start = e
    rows.append((start, dark))
    rows = [r for r in rows if r[1] - r[0] > MAX_LINE_HEIGHT]  # 二重線の片側などの細い切れ端

    count = len(rows)
    height = (dark - top) / count
    if height < MIN_ROW_HEIGHT or count > MAX_ROWS:
        raise ValueError("行の高さを読み取れませんでした")
    for k, (s, _) in enumerate(rows):
        if abs(s - (top + k * height)) > ROW_TOLERANCE:
            raise ValueError("行の高さがそろっていませんでした")
    return top, height, count


def moved_far(before, after, row_height):
    """マウスが before から after へ、行 MOVE_ROWS 個分より遠くへ動いたか。"""
    return math.dist(before, after) > row_height * MOVE_ROWS


def row_color(colors, layout, index):
    """index 行目（0 始まり）の中で一番多い色。区切り線の近くと読めない列は数えない。なければ None。

    colors は row_colors の結果（一覧の上端から）、layout は read_rows の結果（1 行目の中央と行の高さ）。
    """
    from collections import Counter

    height = layout["row_height"]
    top = layout["y"] - height / 2 + height * index
    start, end = round(top) + MAX_LINE_HEIGHT, round(top + height) - MAX_LINE_HEIGHT
    counts = Counter(c for c in colors[max(start, 0):max(end, 0)] if c is not None)
    return counts.most_common(1)[0][0] if counts else None


def row_point(settings, grid_rect, index):
    """index 行目（0 始まり）を右クリックする画面座標。一覧の下端を越えるなら None。"""
    left, top, right, bottom = grid_rect
    x = left + settings["x"]
    y = top + round(settings["y"] + settings["row_height"] * index)
    if y >= bottom - ROW_MARGIN:
        return None
    return x, y


def load_settings(path):
    """記録した行の位置を読む。ないか壊れていれば None（測り直す）。"""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(data, dict) or data.get("version") != SETTINGS_VERSION:
        return None
    if not all(isinstance(data.get(k), (int, float)) and not isinstance(data.get(k), bool)
               for k in SETTINGS_KEYS):
        return None
    return data


def load_folder_record(path):
    """記録した保存先を読む。ない・空・壊れている・絶対パスでなければ None。

    メモ帳で直されても読めるように、BOM 付きの UTF-8 も受け付け、前後の空白を除く。
    """
    try:
        text = Path(path).read_text(encoding="utf-8-sig").strip()
    except (OSError, ValueError):
        return None
    if not text:
        return None
    folder = Path(text)
    return folder if folder.is_absolute() else None


def save_folder_record(path, folder):
    """保存先を記録する（書けなければ OSError）。"""
    Path(path).write_text(f"{folder}\n", encoding="utf-8")


def initial_folder(record_path, default):
    """起動したときの保存先と、知らせる文（なければ None）。記録したフォルダがなくなっていたら既定に戻す。"""
    folder = load_folder_record(record_path)
    if folder is None or folder == Path(default):
        return Path(default), None
    if folder.is_dir():
        return folder, None
    return Path(default), f"前回の保存先（{folder}）が見つからないので、{default} に戻しました"


def check_folder(folder, default):
    """保存先に使えるか確かめる。使えなければ理由、使えれば None。

    フォルダを作るのは既定（デスクトップ\\症例ファイル）のときだけ。書き込めるかは一時ファイルを作って試す。
    """
    folder = Path(folder)
    try:
        if not folder.is_dir():
            if folder != Path(default):
                return "保存先のフォルダが見つかりません"
            folder.mkdir()
        with tempfile.TemporaryFile(dir=folder):
            pass
    except OSError as e:
        return f"保存先のフォルダに書き込めません（{type(e).__name__}）"
    return None


def delete_message(folder, old):
    """前回のファイルを消してよいか聞く文。old は numbered_files の結果（空でない）。"""
    return (f"保存先のフォルダ\n{folder}\nに、前回のファイルが {len(old)} 件あります"
            f"（{old[0].name} ～ {old[-1].name}）。\n\n削除して始めますか？")


def clean_url(text):
    """問診 Web の URL を確かめる。前後の空白を除いた URL（空なら ""）、使えなければ None。

    使えるのは http:// か https:// で始まり、サーバの名前があり、空白を含まないもの。
    """
    text = (text or "").strip()
    if not text:
        return ""
    if any(c.isspace() for c in text):
        return None
    try:
        parts = urllib.parse.urlsplit(text)
        host = parts.hostname
    except ValueError:
        return None
    if parts.scheme.lower() not in ("http", "https") or not host:
        return None
    return text


def load_url_record(path):
    """記録した問診 Web の URL を読む。ない・空・壊れている・使えない URL なら ""。"""
    try:
        text = Path(path).read_text(encoding="utf-8-sig")
    except (OSError, ValueError):
        return ""
    return clean_url(text) or ""


def save_url_record(path, url):
    """問診 Web の URL を記録する（空なら空のファイル。書けなければ OSError）。"""
    Path(path).write_text(f"{url}\n" if url else "", encoding="utf-8")


def load_bulk_record(path):
    """記録した一括登録のチェックを読む。off のときだけ False（ない・壊れている・ほかの中身なら True）。"""
    try:
        text = Path(path).read_text(encoding="utf-8-sig")
    except (OSError, ValueError):
        return True
    return text.strip().lower() != "off"


def save_bulk_record(path, enabled):
    """一括登録のチェックを記録する（書けなければ OSError）。"""
    Path(path).write_text("on\n" if enabled else "off\n", encoding="utf-8")


def bulk_url(url):
    """問診 Web を一括登録つきで開く URL（clean_url を通した URL に bulk=1 を足す。すでにあれば足し直す）。"""
    parts = urllib.parse.urlsplit(url)
    kept = [q for q in parts.query.split("&") if q and q.split("=", 1)[0] != "bulk"]
    query = "&".join(kept + [BULK_PARAM])
    return urllib.parse.urlunsplit((parts.scheme, parts.netloc, parts.path or "/", query, parts.fragment))


def rects_overlap(a, b):
    """画面の矩形 (左, 上, 右, 下) どうしが重なるか（辺が接するだけなら重ならない）。"""
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def error_report(exc_type, tb):
    """error_log.txt に書く文。例外の種類と場所（ファイル・行・関数）だけで、メッセージとソースの行は書かない。

    COM のエラーのメッセージには Excel の中身が入り得るため（画面の表示も種類名だけにしている）。
    """
    lines = [f"{time.strftime('%Y-%m-%d %H:%M:%S')} case-export v{VERSION}",
             getattr(exc_type, "__name__", str(exc_type))]
    lines += [f'  File "{f.filename}", line {f.lineno}, in {f.name}'  # ソースの行は書かない
              for f in traceback.extract_tb(tb)]
    return "\n".join(lines) + "\n\n"


def log_error(exc_type, tb):
    """思わぬエラーを error_log.txt に追記する。書けなくても止めない。"""
    try:
        with open(program_dir() / ERROR_LOG, "a", encoding="utf-8") as f:
            f.write(error_report(exc_type, tb))
    except Exception:  # noqa: BLE001
        pass


class QueueWriter:
    """print の文字をウィンドウへ送る書き手（待ち行列に積むだけ。どのスレッドから書いても例外を出さない）。

    黒い画面があるとき（python で直接起動したとき）は、そちらにも書く。
    """

    encoding = "utf-8"
    errors = "replace"

    def __init__(self, output, original=None):
        self.output = output
        self.original = original

    def write(self, text):
        try:
            self.output.put(str(text))
        except Exception:  # noqa: BLE001
            pass
        if self.original is not None:
            try:
                self.original.write(text)
            except Exception:  # noqa: BLE001
                pass
        return len(text)

    def flush(self):
        if self.original is not None:
            try:
                self.original.flush()
            except Exception:  # noqa: BLE001
                pass

    def isatty(self):
        return False


def call(fn, tries=20, wait=0.25):
    """COM の呼び出し。Excel が取り込み中なら少し待ってやり直す。"""
    global busy_rejections
    for i in range(tries):
        try:
            return fn()
        except Exception as e:  # noqa: BLE001
            if getattr(e, "hresult", None) in BUSY_HRESULTS:
                busy_rejections += 1
            if getattr(e, "hresult", None) in BUSY_HRESULTS and i < tries - 1:
                time.sleep(wait)
                continue
            raise


# ---------------------------------------------------------------- Windows 側


def desktop_dir():
    """デスクトップの場所を Windows に聞く（OneDrive に移していても正しく取れる）。"""
    import ctypes

    buf = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(None, 0x0010, None, 0, buf) != 0:  # CSIDL_DESKTOPDIRECTORY
        return Path.home() / "Desktop"
    return Path(buf.value)


def choose_folder(default):
    """「開始」が押されるまで待ち、使える保存先・問診 Web の URL（なければ ""）・一括登録のチェックを返す。
    前回の NNN.xls は確かめてから削除する。

    使えないとき・URL が使えないとき・削除しないとき・削除できなかったときは、選び直せる状態に戻る。
    """
    while True:
        folder = UI.wait_start()
        with UI.lock:
            url = clean_url(UI.url)
            bulk = UI.bulk
        print(f"保存先: {folder}")
        if url is None:
            print("※ 問診 Web の URL は http:// か https:// で始めてください（使わないときは空にします）。"
                  "直してから「開始」を押してください。")
            continue
        if url:
            print(f"問診 Web: {url}（{'保存し終えたら一括登録する' if bulk else '一括登録しない'}）")
        else:
            print("問診 Web: なし（一括登録は始めません）")
        problem = check_folder(folder, default)
        if problem:
            print(f"※ {problem}。保存先を選び直してから「開始」を押してください。")
            continue
        try:
            save_folder_record(program_dir() / FOLDER_RECORD, folder)
        except OSError as e:
            print(f"※ 保存先を記録できませんでした（{type(e).__name__}）。次回は選び直してください。")
        try:
            save_url_record(program_dir() / URL_RECORD, url)
        except OSError as e:
            print(f"※ 問診 Web の URL を記録できませんでした（{type(e).__name__}）。次回は入れ直してください。")
        try:
            save_bulk_record(program_dir() / BULK_RECORD, bulk)
        except OSError as e:
            print(f"※ 一括登録のチェックを記録できませんでした（{type(e).__name__}）。次回は選び直してください。")
        old = numbered_files(folder)
        if not old:
            return folder, url, bulk
        if not UI.ask(delete_message(folder, old)):
            print("前回のファイルを削除しませんでした。保存先を確かめてから、もう一度「開始」を押してください。")
            continue
        try:
            for path in old:  # 確かめたときに数えたファイルだけを消す
                path.unlink()
        except OSError as e:
            print(f"※ 前回のファイルを削除できませんでした（{type(e).__name__}）。"
                  "開いていないか確認してから、もう一度「開始」を押してください。")
            continue
        print(f"{len(old)} 件削除しました。")
        return folder, url, bulk


def excel_windows():
    import win32gui

    hwnd = 0
    while True:
        hwnd = win32gui.FindWindowEx(0, hwnd, "XLMAIN", None)
        if not hwnd:
            return
        yield hwnd


def find_target(app):
    for i in range(1, call(lambda: app.Workbooks.Count) + 1):
        wb = call(lambda: app.Workbooks(i))
        if is_target(call(lambda: wb.FullName)):
            return wb
    return None


class Pending:
    """見つけたが、まだ書き込み完了を待っているブック。"""

    def __init__(self, app, wb):
        self.app = app
        self.wb = wb
        self.last_hash = None
        self.stable = 0
        self.failures = 0
        # 計測（time.monotonic の時刻と秒数）
        self.found = time.monotonic()  # 見張りがこのブックを見つけた時刻
        self.ready = None       # 書き込み完了とみなした時刻
        self.save_secs = None   # SaveCopyAs にかかった秒数
        self.close_secs = None  # ブックを閉じて Excel を終了するまでの秒数
        self.anesthesia_secs = None  # 書き込み完了から麻酔の欄を読み終えるまでの秒数
        self.busy_found = busy_rejections  # 見つけた時点の断られた回数（通算）
        self.busy_ready = None  # 書き込み完了とみなした時点の断られた回数（通算）
        self.busy_done = None   # 片付けた時点の断られた回数（通算）
        self.late_failures = 0  # 書き込み完了のあと、やり直しても読めなかった回数


class Watcher:
    def __init__(self, folder, end_on_repeat=False):
        self.folder = folder
        self.end_on_repeat = end_on_repeat  # 自動のとき、直前と同じ内容が開いたら一覧の終わりとみなす
        self.apps = {}      # Excel ウィンドウ -> Application（接続はなるべく 1 ウィンドウ 1 回）
        self.pending = {}   # Excel ウィンドウ -> Pending
        self.skipped = set()  # 保存や読み取りに失敗し、ブックが開いたままかもしれない Excel
        self.connect_failures = {}  # Excel ウィンドウ -> 続けて接続に失敗した回数
        self.saved = {}     # 内容の指紋 -> ファイル名
        self.number = 0
        self.count = 0
        self.excluded = 0
        self.last_seen = None   # 直前に開いた（保存か除外した）内容の指紋
        self.repeated = False   # 直前と同じ内容が開いた（一覧の終わり）
        self.finished = 0       # 保存・飛ばし・終わりの判定のどれかで片付けたブックの数
        self.last_done = None   # 最後に片付けた Excel ウィンドウ
        self.last_pending = None  # 最後に片付けたブック（計測の表示に使う）

    def poll(self):
        from inspect_ui import excel_app_from_window

        for hwnd in list(excel_windows()):
            if hwnd in self.skipped or hwnd in self.pending:
                continue
            try:
                app = self.apps.get(hwnd)
                if app is None:
                    app = excel_app_from_window(hwnd)
                    if app is None:  # まだブックが開いていない
                        continue
                    self.apps[hwnd] = app
                wb = find_target(app)
            except Exception as e:  # noqa: BLE001 - Excel の起動中など。次の回に接続し直す
                self.apps.pop(hwnd, None)
                n = self.connect_failures[hwnd] = self.connect_failures.get(hwnd, 0) + 1
                if n == MAX_FAILURES:  # 起動中の一時的な失敗は黙って待ち、続くときだけ一度知らせる
                    print(f"※ Excel に接続できません（{type(e).__name__}）。"
                          "保存されなければ、この患者は手で保存してください。")
                continue
            self.connect_failures.pop(hwnd, None)
            if wb is not None:  # 手術依頼箋ではないブックには触らない
                self.pending[hwnd] = Pending(app, wb)

        for hwnd, p in list(self.pending.items()):
            self.check(hwnd, p)

    def done(self, hwnd, skip=False):
        self.last_pending = self.pending.pop(hwnd, None)
        if self.last_pending is not None:
            self.last_pending.busy_done = busy_rejections
        self.finished += 1
        self.last_done = hwnd
        if skip:  # 同じブックを何度も保存しないように、この Excel はもう見ない
            self.skipped.add(hwnd)

    def check(self, hwnd, p):
        try:
            ready = bool(call(lambda: p.app.Ready))
            values = call(lambda: p.wb.Worksheets(DATA_SHEET).UsedRange.Value)
        except Exception:  # noqa: BLE001
            p.failures += 1
            if p.ready is not None:
                p.late_failures += 1
            if p.failures >= MAX_FAILURES:
                print("※ 開いた Excel を読み取れなかったので飛ばしました。この患者は手で保存してください。")
                self.done(hwnd, skip=True)
            return
        p.failures = 0
        p.last_hash, p.stable = update_stability(p.last_hash, p.stable, content_hash(values), ready)
        if p.stable < STABLE_COUNT:
            return
        if p.ready is None:
            p.ready = time.monotonic()
            p.busy_ready = busy_rejections
        if self.end_on_repeat and p.last_hash == self.last_seen:
            self.repeated = True  # 一覧の下の空いた行を右クリックすると、最後の患者がもう一度開く
            self.close(hwnd, p)
            return
        try:
            sheet = call(lambda: p.wb.Worksheets(DATA_SHEET))
            b14, c14 = (call(lambda a=a: sheet.Range(a).Value) for a in ANESTHESIA_CELLS)
        except Exception:  # noqa: BLE001
            p.failures += 1  # 次の回に読み直す
            p.late_failures += 1
            return
        if p.anesthesia_secs is None:
            p.anesthesia_secs = time.monotonic() - p.ready
        self.last_seen = p.last_hash
        if is_excluded(b14, c14):
            self.excluded += 1
            print(f"局所麻酔なので保存せずに閉じました（除外 {self.excluded} 件目）")
            self.close(hwnd, p)
        else:
            self.save(hwnd, p)

    def save(self, hwnd, p):
        self.number = next_number(self.folder, self.number + 1)
        target = self.folder / file_name(self.number)
        try:
            start = time.monotonic()
            call(lambda: p.wb.SaveCopyAs(str(target)))
            p.save_secs = time.monotonic() - start
            if not target.exists():
                raise OSError("保存したファイルが見つかりません")
        except Exception as e:  # noqa: BLE001
            print(f"※ {target.name} の保存に失敗しました（{type(e).__name__}）。この患者は手で保存してください。")
            self.done(hwnd, skip=True)
            return
        self.count += 1
        print(f"{target.name} を保存しました（{self.count} 件目）")
        same = self.saved.setdefault(p.last_hash, target.name)
        if same != target.name:
            print(f"  ※ {same} と内容が同じです。同じ患者を 2 回開いていないか確認してください。")
        self.close(hwnd, p)

    def close(self, hwnd, p):
        """ブックを保存せずに閉じ、ほかにブックがなければ Excel も終了する。"""
        start = time.monotonic()
        try:
            call(lambda: p.wb.Close(False))  # 保存せずに閉じる（手で閉じるのと同じ）
        except Exception:  # noqa: BLE001
            print("  ※ ブックを閉じられませんでした。手で閉じてください。")
            self.done(hwnd, skip=True)
            return
        self.quit_if_empty(hwnd, p.app)
        p.close_secs = time.monotonic() - start
        self.done(hwnd)

    def quit_if_empty(self, hwnd, app):
        """ブックが残っていなければ Excel ごと終了する（手で × を押すのと同じ）。"""
        self.apps.pop(hwnd, None)  # 接続を持ったままだと終了を止めてしまうので手放す
        try:
            if call(lambda: app.Workbooks.Count) == 0:
                call(lambda: app.Quit())
        except Exception:  # noqa: BLE001
            print("  ※ Excel を終了できませんでした。手で閉じてください。")


def watch(folder):
    import pythoncom

    watcher = Watcher(folder)
    if UI is not None:
        UI.set_state("watch")  # 「中止」を「終了」にする（知らせを受けて見張りを終える）
    print("見張っています。電子カルテで患者を右クリック →「発行プレビュー」してください。")
    print("終わったら「終了」を押します。")
    try:
        while True:
            pythoncom.PumpWaitingMessages()
            watcher.poll()
            time.sleep(POLL_SECONDS)
    except KeyboardInterrupt:
        pass
    return watcher.count, watcher.excluded


# ---------------------------------------------------------------- 自動操作（第 3 段階）


def set_dpi_aware():
    """座標を実際の画面の点で扱う（拡大率が 100% 以外でもずれないように）。"""
    import ctypes

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # PROCESS_SYSTEM_DPI_AWARE
    except Exception:  # noqa: BLE001 - 古い Windows
        ctypes.windll.user32.SetProcessDPIAware()


def system_dpi():
    import ctypes

    try:
        return int(ctypes.windll.user32.GetDpiForSystem())
    except Exception:  # noqa: BLE001 - 古い Windows
        user32, gdi32 = ctypes.windll.user32, ctypes.windll.gdi32
        hdc = user32.GetDC(0)
        try:
            return int(gdi32.GetDeviceCaps(hdc, 88))  # LOGPIXELSX
        finally:
            user32.ReleaseDC(0, hdc)


def program_dir():
    """main.exe のあるフォルダ（設定ファイルを置く）。"""
    return Path(sys.argv[0]).resolve().parent


def find_dialog():
    import win32gui

    hwnd = 0
    while True:
        hwnd = win32gui.FindWindowEx(0, hwnd, DIALOG_CLASS, None)
        if not hwnd:
            return None
        if win32gui.IsWindowVisible(hwnd) and DIALOG_TITLE in win32gui.GetWindowText(hwnd):
            return hwnd


def find_grid(dialog):
    import win32gui

    found = []

    def visit(hwnd, _):
        if win32gui.GetClassName(hwnd) == GRID_CLASS and win32gui.IsWindowVisible(hwnd):
            found.append(hwnd)
        return True

    win32gui.EnumChildWindows(dialog, visit, None)
    return found[0] if len(found) == 1 else None


def wait_dialog():
    """手術予定表発行ダイアログが開くまで待つ（開くのは手で行う）。"""
    dialog = find_dialog()
    if dialog:
        print("手術予定表発行ダイアログが開いているので、そのまま使います。")
        return dialog
    print("手術予定表発行ダイアログを開いてください（開くと先に進みます。やめるときは「中止」）…")
    while not dialog:
        time.sleep(POLL_SECONDS)
        dialog = find_dialog()
    time.sleep(DIALOG_SETTLE)
    print(timing_line([("ダイアログが出てから一覧が埋まるまでの待ち", DIALOG_SETTLE)]))
    return dialog


def cursor_pos():
    import win32api

    return tuple(win32api.GetCursorPos())


def measure(grid, dpi):
    import win32gui

    UI.focus()  # Enter がこのウィンドウに届くように（前に出せないときは手でクリックしてもらう）
    print("患者一覧の 1 行目の位置を測ります。このウィンドウをクリックしてから、クリックせずにマウスを")
    print("1 行目の患者の名前か日付の上に置いて（チェックボックスは避けてください）、Enter を押してください。")
    while True:
        UI.wait_enter()
        rect = win32gui.GetWindowRect(grid)
        if UI.overlaps(rect):
            print("※ このウィンドウが患者一覧に重なっています。ずらしてから、もう一度 Enter を押してください。")
            continue
        try:
            return make_settings(cursor_pos(), rect, dpi)
        except ValueError as e:
            print(f"※ {e}。マウスを置き直して、もう一度 Enter を押してください。")


def wants_settings(argv):
    """起動の指定に SETTINGS_OPTION があるか（settings.json を使うか）。"""
    return SETTINGS_OPTION in argv[1:]


def ensure_settings(grid, use_file):
    """1 行目の位置を返す。use_file でなければ settings.json を読まず作らず、毎回測る。"""
    path = program_dir() / SETTINGS_NAME
    dpi = system_dpi()
    if not use_file:
        if path.exists():
            print(f"{path.name} は使いません（使うときは {SETTINGS_BAT} から起動してください）。")
        return measure(grid, dpi)
    settings = load_settings(path)
    if settings is not None and settings["dpi"] == dpi:
        print(f"1 行目の位置は {path.name} を使います（測り直すときはこのファイルを削除してください）。")
        return settings
    if settings is not None:
        print("表示の拡大率が前回測ったときと違うので、測り直します。")
    elif path.exists():
        print(f"{path.name} が古い形式か壊れているので、測り直します。")
    settings = measure(grid, dpi)
    try:
        path.write_text(json.dumps(settings, indent=2), encoding="utf-8")
        print(f"1 行目の位置を {path.name} に記録しました。")
    except OSError as e:
        print(f"※ 1 行目の位置を記録できませんでした（{type(e).__name__}）。次回も測ります。")
    return settings


def bring_to_front(dialog):
    try:
        from pywinauto.controls.hwndwrapper import HwndWrapper

        HwndWrapper(dialog).set_focus()
    except Exception:  # noqa: BLE001 - 前に出せなくても、隠れていなければ右クリックできる
        pass


def grid_visible_at(grid, point):
    """その点で一番上にあるのが患者一覧か（ほかの画面に隠れていないか）。"""
    import win32gui

    hwnd = win32gui.WindowFromPoint(point)
    return hwnd == grid or bool(win32gui.IsChild(grid, hwnd))


def post_click(grid, point):
    """患者一覧のその点（画面座標）へ右クリックの知らせを送る。

    ほかの画面に隠れていても届く。ただし電子カルテは送った位置ではなく本物のカーソルの位置で行を決める
    ので、カーソルは open_menu で先にその点へ移しておく。送るだけなので、メニューが出たかは find_menu で確かめる。SendMessage だとメニューが閉じるまで戻らないので
    PostMessage で送る。送り先の部品の種類名を返す。
    """
    import ctypes
    from ctypes import wintypes

    import win32api
    import win32con
    import win32gui

    user32 = ctypes.windll.user32
    user32.ChildWindowFromPointEx.restype = wintypes.HWND
    user32.ChildWindowFromPointEx.argtypes = [wintypes.HWND, wintypes.POINT, wintypes.UINT]
    target = grid
    while True:  # その点にある一番奥の子の画面に送る
        x, y = win32gui.ScreenToClient(target, point)
        child = user32.ChildWindowFromPointEx(target, wintypes.POINT(x, y), 0x0001)  # CWP_SKIPINVISIBLE
        if not child or child == target:
            break
        target = child
    x, y = win32gui.ScreenToClient(target, point)
    lparam = win32api.MAKELONG(x & 0xFFFF, y & 0xFFFF)
    win32gui.PostMessage(target, win32con.WM_MOUSEMOVE, 0, lparam)
    win32gui.PostMessage(target, win32con.WM_RBUTTONDOWN, win32con.MK_RBUTTON, lparam)
    win32gui.PostMessage(target, win32con.WM_RBUTTONUP, 0, lparam)
    return win32gui.GetClassName(target)


def wait_menu(pid, shown=True, timeout=MENU_TIMEOUT):
    """電子カルテのメニューが出る（shown が False なら消える）まで待つ。間に合えば True。"""
    end = time.monotonic() + timeout
    while (find_menu(pid) is not None) != shown:
        if time.monotonic() >= end:
            return False
        time.sleep(0.1)
    return True


def close_menu(pid, keys=False):
    """出ているメニューを選ばずに閉じる。閉じれば True。

    まずメニューへ Esc の知らせを送る（前面のほかの画面にキーが入らない）。閉じなければ、keys のときだけ
    キーボードの Esc を押す（ダイアログが前面にあるときだけ使う）。
    """
    import win32con
    import win32gui

    menu = find_menu(pid)
    if menu is None:
        return True
    try:
        win32gui.PostMessage(menu, win32con.WM_KEYDOWN, win32con.VK_ESCAPE, 0)
        win32gui.PostMessage(menu, win32con.WM_KEYUP, win32con.VK_ESCAPE, 0)
    except Exception:  # noqa: BLE001 - その間に閉じていた
        pass
    if wait_menu(pid, shown=False, timeout=1):
        return True
    if not keys:
        return False
    from pywinauto import keyboard

    keyboard.send_keys("{ESC}")
    return wait_menu(pid, shown=False)


CURSOR_MOVED = "メニューが出る前にカーソルが動かされた"


def clip_cursor(point=None):
    """カーソルを point の 1 点に固定する（手でマウスを動かしても動かない）。None なら固定を外す。"""
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    user32.ClipCursor.argtypes = [ctypes.POINTER(wintypes.RECT)]
    if point is None:
        user32.ClipCursor(None)
    else:
        x, y = point
        user32.ClipCursor(ctypes.byref(wintypes.RECT(x, y, x + 1, y + 1)))


def wait_still(timeout=10):
    """マウスが STILL_SECONDS 秒動かなくなるまで待つ（長くても timeout 秒）。"""
    end = time.monotonic() + timeout
    last, since = cursor_pos(), time.monotonic()
    while time.monotonic() < end:
        time.sleep(0.05)
        now = cursor_pos()
        if now != last:
            last, since = now, time.monotonic()
        elif time.monotonic() - since >= STILL_SECONDS:
            return


def open_menu(grid, point, pid):
    """カーソルを一瞬借りて point へ右クリックし、メニューが出るまで待つ。(出たか, 説明) を返す。

    本物のカーソルをその点へ移して固定してから右クリックの知らせを送り、メニューが出たら固定を外して
    元の位置に戻す（電子カルテはカーソルの位置で行を決めるため）。固定は長くても CLIP_SECONDS 秒で、必ず外す。
    メニューが出たときにカーソルが手で動かされていたら、違う行かもしれないのでメニューを閉じ、
    説明を CURSOR_MOVED にする。
    """
    import win32api

    home = cursor_pos()
    try:
        clip_cursor(point)
        win32api.SetCursorPos(point)
        target = post_click(grid, point)
        shown = wait_menu(pid, timeout=CLIP_SECONDS)
        if not shown:  # なかなか出ないので、固定を外して待ち続ける
            clip_cursor(None)
            shown = wait_menu(pid, timeout=MENU_TIMEOUT - CLIP_SECONDS)
        moved = shown and cursor_pos() != tuple(point)
    finally:
        clip_cursor(None)
        win32api.SetCursorPos(home)
    if not shown:
        return False, f"送った右クリックでメニューが出なかった（送り先: {target}）"
    if moved:
        close_menu(pid)
        return False, CURSOR_MOVED
    return True, f"送り先: {target}"


def try_post_click(grid, layout, pid):
    """カーソルを一瞬借りる方法で、送った行が選ばれるかを 2 行目で試す。

    read_rows の直後（1 行目が選ばれて青く、マウスは 1 行目の上）に呼ぶ。2 行目へ右クリックを送って
    メニューが出たら閉じ、青い行が 2 行目に移ったかを画面の色で確かめる。
    (使えるか, 説明) を返す。説明は通らなかった理由と送り先の部品の種類名・行の色の数値（患者情報は含まない）。
    """
    import win32gui

    rect = win32gui.GetWindowRect(grid)
    point = row_point(layout, rect, 1)
    if point is None:
        return False, "2 行目が一覧の下端にかかっていた"
    before = row_colors(capture(rect))
    selected = row_color(before, layout, 0)
    if selected is None:
        return False, "1 行目（選ばれた行）の色を読めなかった"
    if row_color(before, layout, 1) == selected:
        return False, f"2 行目が 1 行目と同じ色だった（{selected}）"
    shown, detail = open_menu(grid, point, pid)
    if not shown:
        close_menu(pid, keys=True)
        return False, detail
    if not close_menu(pid, keys=True):  # 試しなので選ばずに閉じる（ダイアログは前面にある）
        return False, f"メニューを閉じられなかった（{detail}）"
    time.sleep(0.5)
    after = row_colors(capture(rect))
    if row_color(after, layout, 1) == selected and row_color(after, layout, 0) != selected:
        return True, detail
    return False, (f"青い行が 2 行目に移らなかった（{detail}。選ばれた色 {selected}、"
                   f"試す前 1 行目 {row_color(before, layout, 0)}・2 行目 {row_color(before, layout, 1)}、"
                   f"試した後 1 行目 {row_color(after, layout, 0)}・2 行目 {row_color(after, layout, 1)}）")


def find_menu(pid):
    import win32gui
    import win32process

    hwnd = 0
    while True:
        hwnd = win32gui.FindWindowEx(0, hwnd, MENU_CLASS, None)
        if not hwnd:
            return None
        if (win32gui.IsWindowVisible(hwnd)
                and win32process.GetWindowThreadProcessId(hwnd)[1] == pid):
            return hwnd


def choose_preview(pid):
    """右クリックで出たメニューの「発行プレビュー」を選ぶ。出なければ False。"""
    from pywinauto import Desktop, keyboard

    end = time.monotonic() + MENU_TIMEOUT
    menu = None
    while menu is None and time.monotonic() < end:
        menu = find_menu(pid)
        if menu is None:
            time.sleep(0.1)
    if menu is None:
        return False
    item = Desktop(backend="uia").window(handle=menu).child_window(
        title=MENU_ITEM, control_type="MenuItem")
    try:
        item.wait("exists", timeout=MENU_TIMEOUT)
    except Exception:  # noqa: BLE001
        keyboard.send_keys("{ESC}")  # 思っていたメニューと違う。閉じて止める
        return False
    try:
        item.invoke()
    except Exception:  # noqa: BLE001 - 部品として押せなければ、手と同じようにクリックする
        item.click_input()
    return True


def wait_finished(watcher, before):
    """開いた Excel を保存する（か、終わりと判定する）まで待つ。時間切れなら False。"""
    import pythoncom

    end = time.monotonic() + EXCEL_TIMEOUT
    while time.monotonic() < end:
        pythoncom.PumpWaitingMessages()
        watcher.poll()
        if watcher.finished > before:
            return True
        time.sleep(POLL_SECONDS)
    return False


def wait_closed(hwnd):
    """Excel の画面が消えるまで待つ。時間切れなら False。"""
    import win32gui

    end = time.monotonic() + CLOSE_TIMEOUT
    while hwnd and win32gui.IsWindow(hwnd) and win32gui.IsWindowVisible(hwnd):
        if time.monotonic() >= end:
            return False
        time.sleep(POLL_SECONDS)
    return True


def capture(rect):
    """画面の rect の範囲の色を [行][列] -> (r, g, b) で返す。メモリの中だけで使い、保存しない。"""
    import ctypes
    from ctypes import wintypes

    left, top, right, bottom = rect
    width, height = right - left, bottom - top
    user32, gdi32 = ctypes.windll.user32, ctypes.windll.gdi32
    user32.GetDC.restype = wintypes.HDC
    user32.GetDC.argtypes = [wintypes.HWND]
    user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
    gdi32.CreateCompatibleDC.restype = wintypes.HDC
    gdi32.CreateCompatibleDC.argtypes = [wintypes.HDC]
    gdi32.CreateCompatibleBitmap.restype = wintypes.HBITMAP
    gdi32.CreateCompatibleBitmap.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int]
    gdi32.SelectObject.restype = wintypes.HGDIOBJ
    gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
    gdi32.BitBlt.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                             wintypes.HDC, ctypes.c_int, ctypes.c_int, wintypes.DWORD]
    gdi32.GetDIBits.argtypes = [wintypes.HDC, wintypes.HBITMAP, wintypes.UINT, wintypes.UINT,
                                ctypes.c_void_p, ctypes.c_void_p, wintypes.UINT]
    gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
    gdi32.DeleteDC.argtypes = [wintypes.HDC]

    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
                    ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD),
                    ("biCompression", wintypes.DWORD), ("biSizeImage", wintypes.DWORD),
                    ("biXPelsPerMeter", wintypes.LONG), ("biYPelsPerMeter", wintypes.LONG),
                    ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD)]

    screen = user32.GetDC(None)
    memory = gdi32.CreateCompatibleDC(screen)
    bitmap = gdi32.CreateCompatibleBitmap(screen, width, height)
    buf = ctypes.create_string_buffer(width * height * 4)
    try:
        old = gdi32.SelectObject(memory, bitmap)
        gdi32.BitBlt(memory, 0, 0, width, height, screen, left, top, 0x00CC0020)  # SRCCOPY
        gdi32.SelectObject(memory, old)  # GetDIBits はビットマップを DC から外して呼ぶ
        header = BITMAPINFOHEADER(ctypes.sizeof(BITMAPINFOHEADER), width, -height, 1, 32)  # 上の行から
        if gdi32.GetDIBits(memory, bitmap, 0, height, buf, ctypes.byref(header), 0) != height:
            raise ValueError("画面を読み取れませんでした")
    finally:
        gdi32.DeleteObject(bitmap)
        gdi32.DeleteDC(memory)
        user32.ReleaseDC(None, screen)
    data = buf.raw
    stride = width * 4
    return [[(data[i + 2], data[i + 1], data[i]) for i in range(y * stride, (y + 1) * stride, 4)]
            for y in range(height)]  # BGRA の並び


def read_rows(dialog, grid, settings):
    """1 行目を左クリックして選び、一覧の色から行の位置と人数を読み取る。(行の位置, 人数) を返す。

    行の位置は row_point に渡す形（1 行目の中央と行の高さ）。読み取れなければ ValueError。
    """
    import win32gui
    from pywinauto import mouse

    rect = win32gui.GetWindowRect(grid)
    left, top, right, bottom = rect
    first = (left + settings["x"], top + settings["y"])
    inset = BORDER_INSET + 1
    checks = [first, (left + inset, top + inset), (right - inset, top + inset),
              (left + inset, bottom - inset), (right - inset, bottom - inset)]
    if not all(grid_visible_at(grid, point) for point in checks):
        bring_to_front(dialog)
        time.sleep(0.5)
        if not all(grid_visible_at(grid, point) for point in checks):
            raise ValueError("患者一覧が別の画面に隠れています")
    mouse.click(coords=first)  # 手で左クリックしたときと同じく、1 行目が青くなる
    time.sleep(0.5)
    colors = row_colors(capture(rect))
    try:
        row_top, height, count = analyze_grid(colors, settings["y"])
    except ValueError:
        print(f"一覧の色の帯（上から。1 行目は y={settings['y']} のあたり）:")
        print("\n".join(describe_bands(colors)))
        raise
    layout = {"x": settings["x"], "y": row_top + height / 2, "row_height": height}
    return layout, count


def auto_run(folder, dialog, grid, settings):
    """患者一覧を 1 行目から順に右クリック →「発行プレビュー」して保存する。

    (保存, 除外, 最後まで処理した) を返す。途中で止まったら 3 つめは False（問診 Web の一括登録を始めない）。
    一覧を読み取れなければ None を返す（半自動に切り替える）。
    """
    import win32gui
    import win32process
    from pywinauto import mouse

    start = time.monotonic()
    bring_to_front(dialog)
    try:
        layout, total = read_rows(dialog, grid, settings)
    except ValueError as e:
        print(f"※ 患者一覧を読み取れませんでした（{e}）。")
        return None
    print(timing_line([("一覧の読み取り", time.monotonic() - start)]))
    print(f"患者一覧: {total} 人分の行を見つけました。")
    watcher = Watcher(folder, end_on_repeat=True)
    pid = win32process.GetWindowThreadProcessId(dialog)[1]
    if total >= 2:  # カーソルを一瞬借りる方法を使えるか
        posting, detail = try_post_click(grid, layout, pid)
    else:
        posting, detail = False, "1 人なので試さなかった"
    if posting:
        print(f"カーソルを一瞬借りる方法で右クリックします（{detail}）。")
        print("ここからはマウスを動かしたり、ほかの画面を見たりしてかまいません（1 人ごとにマウスが一瞬止まります。"
              "Excel が前に出てくるので、文字の入力は避けてください）。")
    else:
        print(f"※ カーソルを一瞬借りる方法は使えませんでした（{detail}）。")
        print("マウスで右クリックします。終わるまでマウスとキーボードに触らないでください。")
    last_pos = None
    completed = False
    timing = None  # 直前の患者の計測（次の行を右クリックしたときに「次の行へ」を足して表示する）
    for index in range(total):
        row = index + 1
        point = row_point(layout, win32gui.GetWindowRect(grid), index)
        if point is None:
            print("患者一覧の下端まで処理しました。")
            break
        if (not posting and last_pos is not None
                and moved_far(last_pos, cursor_pos(), layout["row_height"])):
            print("マウスが大きく動いたので止めました。")
            break
        if not posting and not grid_visible_at(grid, point):
            bring_to_front(dialog)
            time.sleep(0.5)
            if not grid_visible_at(grid, point):
                print(f"※ {row} 行目が別の画面に隠れているので止めました。")
                break
        before, saved_before, excluded_before = watcher.finished, watcher.count, watcher.excluded
        clicked = time.monotonic()
        if timing is not None:
            items, counts, gone = timing
            print(timing_line(items + [("次の行へ", clicked - gone)]))
            print(timing_line(counts, unit="回"))
            timing = None
        if posting:
            for attempt in range(MOVE_RETRIES):  # カーソルが動かされたらやり直す
                if attempt:
                    wait_still()
                shown, detail = open_menu(grid, point, pid)
                if shown or detail != CURSOR_MOVED or find_menu(pid) is not None:
                    break
            if not shown and detail == CURSOR_MOVED and find_menu(pid) is None:
                print(f"※ {row} 行目で、カーソルが動かされ続けた（{MOVE_RETRIES} 回）ので止めました。")
                break
            if not shown or not choose_preview(pid):
                print(f"※ {row} 行目でカーソルを一瞬借りる方法を使えなかったので（{detail}）、マウスで右クリックします"
                      "（ここからはマウスとキーボードに触らないでください）。")
                posting = False
                bring_to_front(dialog)
                time.sleep(0.5)
                if not close_menu(pid, keys=True):
                    print(f"※ {row} 行目でメニューを閉じられなかったので止めました。")
                    break
                if not grid_visible_at(grid, point):
                    print(f"※ {row} 行目が別の画面に隠れているので止めました。")
                    break
        if not posting:
            mouse.right_click(coords=point)
            if not choose_preview(pid):
                print(f"※ {row} 行目で「{MENU_ITEM}」のメニューが出なかったので止めました。")
                break
        chosen = time.monotonic()
        last_pos = cursor_pos()
        if not wait_finished(watcher, before):
            print(f"※ {row} 行目で、{EXCEL_TIMEOUT} 秒たっても Excel を保存できなかったので止めました。")
            break
        if watcher.repeated:  # 読み取った人数が多すぎた（念のための止め方）
            print(f"※ {row} 行目で直前と同じ患者が開いたので、保存せずに閉じて止めました。")
            break
        if watcher.count == saved_before and watcher.excluded == excluded_before:  # 保存に失敗した（理由は表示済み）
            print(f"※ {row} 行目で止めました。")
            break
        closing = time.monotonic()
        closed = wait_closed(watcher.last_done)
        gone = time.monotonic()
        p = watcher.last_pending
        timing = (patient_timing(p, clicked, chosen, closing, gone, closed), patient_counts(p), gone)
    else:
        print(f"一覧の最後まで（{total} 人分）処理しました。")
        completed = True
    if timing is not None:
        print(timing_line(timing[0]))
        print(timing_line(timing[1], unit="回"))
    return watcher.count, watcher.excluded, completed


def patient_timing(p, clicked, chosen, closing, gone, closed):
    """1 人分の計測の区切り（timing_line に渡す形）。時刻は time.monotonic の値。"""
    found = p.found if p else None
    ready = p.ready if p else None
    return [
        ("メニュー", chosen - clicked),
        ("Excel が開くまで", None if found is None else found - chosen),
        ("書き込み完了", None if found is None or ready is None else ready - found),
        ("麻酔の欄", p.anesthesia_secs if p else None),
        ("保存", p.save_secs if p else None),
        ("閉じる", p.close_secs if p else None),
        ("画面が消えるまで", gone - closing, "" if closed else "（時間切れ）"),
        ("合計", gone - clicked),
    ]


def patient_counts(p):
    """1 人分の、Excel に断られた回数と読めなかった回数（timing_line に unit="回" で渡す形）。"""
    def diff(a, b):
        return None if a is None or b is None else a - b

    if p is None:
        return [("断られた 完了前", None), ("完了後", None), ("読めなかった", None)]
    end = p.busy_done if p.busy_done is not None else busy_rejections
    if p.busy_ready is None:  # 書き込み完了と判定する前に片付けた
        return [("断られた 完了前", diff(end, p.busy_found)), ("完了後", None), ("読めなかった", None)]
    return [
        ("断られた 完了前", diff(p.busy_ready, p.busy_found)),
        ("完了後", diff(end, p.busy_ready)),
        ("読めなかった", p.late_failures),
    ]


def run(folder, use_file=False):
    """自動で全患者を処理する。患者一覧が見つからなければ半自動に切り替える。

    (保存, 除外, 最後まで処理した) を返す。半自動に切り替えたら 3 つめは False（「終了」で止めるため）。

    use_file なら 1 行目の位置に settings.json を使う（なければ測って記録する）。
    """
    dialog = wait_dialog()
    grid = find_grid(dialog)
    if grid is None:
        print("※ 手術予定表発行ダイアログの患者一覧が見つかりませんでした。半自動に切り替えます。")
        return (*watch(folder), False)
    settings = ensure_settings(grid, use_file)
    wait_confirm(grid)
    result = auto_run(folder, dialog, grid, settings)
    if result is None:
        print("半自動に切り替えます。")
        return (*watch(folder), False)
    return result


def wait_confirm(grid):
    """「自動処理を開始」が押されるまで待つ。このウィンドウが患者一覧に重なっていたら、ずらしてもらう。"""
    import win32gui

    print("「自動処理を開始」を押すと始めます。次の案内が出るまでマウスとキーボードに触らないでください。")
    while True:
        UI.wait_confirm()
        if not UI.overlaps(win32gui.GetWindowRect(grid)):
            return
        print("※ このウィンドウが患者一覧に重なっています。ずらしてから、もう一度「自動処理を開始」を押してください。")


# ---------------------------------------------------------------- ウィンドウ（tkinter）

OUTPUT = queue.Queue()  # print の文字（QueueWriter が積み、ウィンドウが取り出して表示する）
UI = None  # 開いたウィンドウ（Gui）。テストなどでウィンドウがないときは None


class Gui:
    """ウィンドウとメインの処理のやりとり（メインの処理の側）。

    ウィンドウは別のスレッドで動かす（COM はメインでしか使えないので、処理はメインのまま）。
    Tk の部品はウィンドウのスレッドの中だけで作り、使い、閉じる（_Window）。メインとは待ち行列・Event・
    ロックで守った値だけでやりとりし、ウィンドウのスレッドでは pywin32・pywinauto・comtypes を読み込まない。
    メインが待つときは 0.1 秒ごとに確かめる（タイムアウトなしの待ちには、中止の知らせが届かないため）。
    """

    def __init__(self, folder, output, url="", bulk=True):
        self.output = output
        self.commands = queue.Queue()  # メイン → ウィンドウ（(名前, 引数...)）
        self.lock = threading.Lock()
        self.folder = Path(folder)     # 画面で選んでいる保存先（lock で守る）
        self.url = url                 # 「開始」を押したときの問診 Web の URL の欄（確かめる前の文字。lock で守る）
        self.bulk = bool(bulk)         # 「開始」を押したときの一括登録のチェック（lock で守る）
        self.hwnd = None               # ウィンドウの枠のハンドル（重なりを調べる）
        self.ready = threading.Event()
        self.error = None              # ウィンドウを開けなかったときの例外の種類名
        self.pressed = threading.Event()  # 「開始」「自動処理を開始」が押された
        self.entered = threading.Event()  # 測る待ちで Enter が押された
        self.active = True             # メインが処理中（中止の知らせを送ってよい。lock で守る）
        self.interrupted = False       # 中止の知らせを送った（1 回だけ送る。lock で守る）
        self.thread = threading.Thread(target=self._thread_main, name="window", daemon=True)

    # ---- メインの処理から呼ぶ

    def start(self, timeout=GUI_TIMEOUT):
        """ウィンドウを開く。開けたら True。"""
        self.thread.start()
        end = time.monotonic() + timeout
        while not self.ready.wait(0.1):
            if not self.thread.is_alive() or time.monotonic() >= end:
                return False
        return True

    def set_state(self, state):
        self.commands.put(("state", state))

    def _wait(self, event):
        while not event.wait(0.1):
            if not self.thread.is_alive():  # ウィンドウがなくなったら中止と同じに扱う
                raise KeyboardInterrupt
        event.clear()

    def wait_start(self):
        """「開始」が押されるまで待ち、選んでいる保存先を返す。"""
        self.pressed.clear()
        self.set_state("idle")
        self._wait(self.pressed)
        with self.lock:
            return self.folder

    def wait_enter(self):
        """測る待ちにして、Enter が押されるまで待つ。"""
        self.entered.clear()
        self.set_state("measure")
        self._wait(self.entered)

    def wait_confirm(self):
        """「自動処理を開始」が押されるまで待つ。"""
        self.pressed.clear()
        self.set_state("confirm")
        self._wait(self.pressed)

    def ask(self, message):
        """はい・いいえで聞く（既定は「いいえ」）。「はい」なら True。"""
        reply = {"done": threading.Event(), "yes": False}
        self.commands.put(("ask", message, reply))
        self._wait(reply["done"])
        return reply["yes"]

    def overlaps(self, rect):
        """このウィンドウが画面の rect に重なっているか（最小化していれば重ならない）。"""
        import win32gui

        if not self.hwnd or win32gui.IsIconic(self.hwnd):
            return False
        return rects_overlap(win32gui.GetWindowRect(self.hwnd), rect)

    def focus(self):
        """このウィンドウを前に出す。出せなくても止めない（pywinauto の set_focus はマウスを動かすので使わない）。"""
        import ctypes

        try:
            user32 = ctypes.windll.user32
            if user32.IsIconic(self.hwnd):
                user32.ShowWindow(self.hwnd, 9)  # SW_RESTORE
            user32.SetForegroundWindow(self.hwnd)
        except Exception:  # noqa: BLE001
            pass

    def deactivate(self):
        """処理が終わった（このあと中止の知らせは送らない）。"""
        with self.lock:
            self.active = False

    def finish(self):
        """終わった状態にして、ウィンドウが閉じられるまで待つ。"""
        self.deactivate()
        self.commands.put(("finish",))
        while self.thread.is_alive():
            try:
                self.thread.join(0.1)
            except KeyboardInterrupt:  # 終わり際に届いた知らせ。閉じられるまで待ち続ける
                pass

    # ---- ウィンドウのスレッドから呼ぶ

    def interrupt(self):
        """メインに中止の知らせ（Ctrl+C と同じ）を送る。処理中に 1 回だけ。送ったら True。"""
        with self.lock:
            if not self.active or self.interrupted:
                return False
            self.interrupted = True
            _thread.interrupt_main()
            return True

    def _thread_main(self):
        try:
            window = _Window(self)
        except BaseException as e:  # noqa: BLE001 - メインが知らせる
            log_error(type(e), e.__traceback__)
            self.error = type(e).__name__
            return
        try:
            self.ready.set()
            window.root.mainloop()
        finally:
            window.close()
            del window
            gc.collect()  # Tk の部品をこのスレッドで片付ける（ほかのスレッドで消すと落ちる）


class _Window:
    """ウィンドウの部品（ウィンドウのスレッドだけで使う）。

    状態: busy（処理中。「中止」だけ押せる）、idle（保存先・問診 Web の URL・一括登録のチェックを決めて「開始」）、
    measure（Enter で測る）、
    confirm（少し待ってから「自動処理を開始」を押せる）、watch（半自動。「終了」）、done（終わった）。
    Esc には何も割り当てない（電子カルテのメニューを閉じる Esc が前面のこのウィンドウに入ることがある）。
    """

    def __init__(self, gui):
        import tkinter
        from tkinter import filedialog, messagebox

        self.tk, self.filedialog, self.messagebox = tkinter, filedialog, messagebox
        self.gui = gui
        self.state = "busy"
        self.finished = False
        self.close_requested = False
        self.root = tkinter.Tk()
        try:
            self._build()
        except BaseException:
            self.close()
            raise

    def _build(self):
        tk, root = self.tk, self.root
        root.title(f"case-export v{VERSION}")
        root.report_callback_exception = self._callback_error
        root.protocol("WM_DELETE_WINDOW", self._on_close)

        top = tk.Frame(root, padx=8, pady=6)
        top.pack(fill="x")
        tk.Label(top, text="保存先:").pack(side="left")
        self.browse = tk.Button(top, text="参照…", command=self._on_browse, takefocus=0)
        self.browse.pack(side="right")
        self.folder_var = tk.StringVar(root, value=str(self.gui.folder))
        tk.Label(top, textvariable=self.folder_var, anchor="w", justify="left",
                 wraplength=360).pack(side="left", fill="x", expand=True, padx=4)

        web = tk.Frame(root, padx=8)
        web.pack(fill="x", pady=(0, 6))
        tk.Label(web, text="問診 Web の URL:").pack(side="left")
        self.url_var = tk.StringVar(root, value=self.gui.url)
        self.url_entry = tk.Entry(web, textvariable=self.url_var, width=40)
        self.url_entry.pack(side="left", fill="x", expand=True, padx=4)
        check = tk.Frame(root, padx=8)
        check.pack(fill="x", pady=(0, 6))
        self.bulk_var = tk.BooleanVar(root, value=self.gui.bulk)
        # takefocus=0：Space で切り替わらないように（ほかのボタンと同じ）
        self.bulk_check = tk.Checkbutton(check, text="保存し終えたら問診 Web で一括登録する",
                                         variable=self.bulk_var, takefocus=0)
        self.bulk_check.pack(side="left")

        buttons = tk.Frame(root, padx=8)
        buttons.pack(fill="x")
        # takefocus=0：Enter や Space でボタンが押されないように（測るときの Enter で素通りしない）
        self.start = tk.Button(buttons, text="開始", width=16, command=self._on_start, takefocus=0)
        self.start.pack(side="left")
        self.stop = tk.Button(buttons, text="中止", width=10, command=self._on_stop, takefocus=0)
        self.stop.pack(side="left", padx=8)

        body = tk.Frame(root, padx=8, pady=6)
        body.pack(fill="both", expand=True)
        scroll = tk.Scrollbar(body)
        scroll.pack(side="right", fill="y")
        self.log = tk.Text(body, width=60, height=14, wrap="char", font="TkDefaultFont",
                           state="disabled", yscrollcommand=scroll.set)
        self.log.pack(side="left", fill="both", expand=True)
        scroll.config(command=self.log.yview)

        root.bind("<Return>", self._on_enter)
        self._apply_state("busy")
        self._place()
        self.gui.hwnd = int(root.wm_frame(), 16)
        root.after(100, self._tick)

    def _place(self):
        """画面の右下の隅に置く（患者一覧に重ならないように小さめ。常に最前面にはしない）。"""
        root = self.root
        root.update_idletasks()
        margin = int(root.winfo_fpixels("1i") * 0.3)
        x = root.winfo_screenwidth() - root.winfo_reqwidth() - margin
        y = root.winfo_screenheight() - root.winfo_reqheight() - margin * 3  # タスクバーの分も空ける
        root.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        root.update()

    def close(self):
        root, self.root = self.root, None
        if root is not None:
            try:
                root.destroy()
            except Exception:  # noqa: BLE001
                pass
        self.folder_var = self.browse = self.start = self.stop = self.log = None
        self.url_var = self.url_entry = self.bulk_var = self.bulk_check = None

    # ---- 表示

    def _apply_state(self, state):
        self.state = state
        idle = state == "idle"
        self.start.config(text="自動処理を開始" if state == "confirm" else "開始",
                          state="normal" if idle else "disabled")
        self.browse.config(state="normal" if idle else "disabled")
        self.url_entry.config(state="normal" if idle else "disabled")
        self.bulk_check.config(state="normal" if idle else "disabled")
        self.stop.config(text="終了" if state == "watch" else "中止",
                         state="disabled" if state in ("idle", "done") else "normal")
        if state == "confirm":
            self.root.after(CONFIRM_DELAY_MS, self._enable_confirm)

    def _enable_confirm(self):
        if self.root is not None and self.state == "confirm":
            self.start.config(state="normal")

    def _write(self, text):
        self.log.config(state="normal")
        self.log.insert("end", text)
        self.log.see("end")
        self.log.config(state="disabled")

    def _tick(self):
        """print の文字とメインからの指示を取り出して反映する（0.1 秒ごと）。"""
        try:
            texts = []
            while True:
                try:
                    texts.append(self.gui.output.get_nowait())
                except queue.Empty:
                    break
            if texts:
                self._write("".join(texts))
            while self.root is not None:
                try:
                    name, *args = self.gui.commands.get_nowait()
                except queue.Empty:
                    break
                if name == "state":
                    self._apply_state(*args)
                elif name == "ask":
                    self._ask(*args)
                elif name == "finish":
                    self._finish()
        finally:
            if self.root is not None:
                self.root.after(100, self._tick)

    def _ask(self, message, reply):
        try:
            reply["yes"] = bool(self.messagebox.askyesno(
                f"case-export v{VERSION}", message, icon="warning", default="no", parent=self.root))
        finally:
            reply["done"].set()

    def _finish(self):
        self.finished = True
        self._apply_state("done")
        if self.close_requested:
            self.close()

    def _callback_error(self, exc_type, value, tb):
        log_error(exc_type, tb)
        self._write(f"※ 画面で思わぬエラーが起きました（{exc_type.__name__}）。{ERROR_LOG} に記録しました。\n")

    # ---- 操作

    def _on_browse(self):
        if self.state != "idle":
            return
        with self.gui.lock:
            current = self.gui.folder
        chosen = self.filedialog.askdirectory(parent=self.root, initialdir=str(current), mustexist=True,
                                              title="保存先のフォルダを選ぶ")
        if chosen and self.root is not None:
            folder = Path(chosen)
            with self.gui.lock:
                self.gui.folder = folder
            self.folder_var.set(str(folder))

    def _on_start(self):
        if self.state not in ("idle", "confirm"):
            return
        if self.state == "idle":
            with self.gui.lock:
                self.gui.url = self.url_var.get()
                self.gui.bulk = bool(self.bulk_var.get())
        self._apply_state("busy")
        self.gui.pressed.set()

    def _on_enter(self, _event):
        if self.state == "measure":
            self._apply_state("busy")
            self.gui.entered.set()

    def _on_stop(self):
        if self.gui.interrupt():
            self.stop.config(state="disabled")
            self._write("終了しています…\n" if self.state == "watch" else "中止しています…\n")

    def _on_close(self):
        if self.finished or not threading.main_thread().is_alive():
            self.close()
            return
        self.close_requested = True  # 処理を止めてから閉じる（見えないまま動き続けないように）
        if self.gui.interrupt():
            self.stop.config(state="disabled")


def message_box(text):
    """ウィンドウを使えないときの知らせ（黒い画面がないので）。"""
    import ctypes

    try:
        ctypes.windll.user32.MessageBoxW(None, text, f"case-export v{VERSION}", 0x10)  # MB_ICONERROR
    except Exception:  # noqa: BLE001
        pass


def thread_error(args):
    """別スレッドの思わぬエラー（threading.excepthook）。"""
    log_error(args.exc_type, args.exc_traceback)
    print(f"※ 思わぬエラーが起きました（{args.exc_type.__name__}）。{ERROR_LOG} に記録しました。")


def install_output():
    """print とエラーの出し先をウィンドウにする（黒い画面がないと sys.stdout・sys.stderr は None）。"""
    sys.stdout = QueueWriter(OUTPUT, sys.stdout)
    sys.stderr = QueueWriter(OUTPUT, sys.stderr)
    threading.excepthook = thread_error


def main():
    global UI

    if sys.platform != "win32":
        print("このツールは Windows 専用です。")
        return 1
    # 順番を変えないこと：
    # 1. nuitka の exe では comtypes の型ライブラリ日時の比較を避ける（CLAUDE.md 参照）
    if "__compiled__" in globals():
        sys.frozen = True
    # 2. print とエラーの出し先（pywinauto などが読み込み中に出す文字も受ける）
    install_output()
    # 3. 中止の知らせ（interrupt_main）を KeyboardInterrupt として受ける。既定のままでないと何も起きない
    signal.signal(signal.SIGINT, signal.default_int_handler)
    # 4. 拡大率の扱いは、ウィンドウを作る前に決める（あとからでは効かない）
    set_dpi_aware()
    # 5. COM はこのスレッドで最初に初期化する（pythoncom は最初に読み込んだスレッドでだけ初期化する）。
    #    方式は第 2 段階で Excel につながっていた STA に合わせる。
    sys.coinit_flags = 2  # COINIT_APARTMENTTHREADED
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # pywinauto が coinit_flags について出す警告
        import pythoncom  # noqa: F401
        import pywinauto  # noqa: F401
    # 6. ウィンドウを別のスレッドで開く
    default = desktop_dir() / OUTPUT_FOLDER_NAME
    folder, notice = initial_folder(program_dir() / FOLDER_RECORD, default)
    UI = Gui(folder, OUTPUT, load_url_record(program_dir() / URL_RECORD),
             load_bulk_record(program_dir() / BULK_RECORD))
    if not UI.start():
        message_box(f"画面を開けませんでした（{UI.error or '時間切れ'}）。{ERROR_LOG} を確かめてください。")
        return 1

    if notice:
        print(f"※ {notice}。")
    print("保存先・問診 Web の URL・一括登録のチェックを確かめて（保存先を変えるときは「参照…」）、"
          "「開始」を押してください。")
    aborted = False
    try:
        folder, url, bulk = choose_folder(default)
        count, excluded, completed = run(folder, wants_settings(sys.argv))
    except KeyboardInterrupt:
        aborted = True
    UI.deactivate()
    UI.focus()
    if aborted:
        print("\n中止しました。")
        return 1
    print(f"\n終了しました。保存 {count} 件、局所麻酔で除外 {excluded} 件"
          "（合計が一覧の人数と合っているか確かめてください）")
    if url:
        start_bulk(url, count, completed, bulk)
    print("確かめたら、このウィンドウを閉じてください。")
    return 0


def start_bulk(url, count, completed, enabled=True):
    """一括登録のチェックがあり、自動処理を最後まで終えて 1 件以上保存できたら、問診 Web を一括登録つきでブラウザに開く。

    チェックなしを先に見る（途中で止まった回に「最後まで終えていない」と出して、チェックで止めたことと食い違わないように）。
    """
    if not enabled:
        print("一括登録しない設定なので、問診 Web は開きませんでした。")
        return
    if not completed:
        print("※ 自動処理を最後まで終えていないので、問診 Web の一括登録は始めませんでした"
              "（登録するときは、問診 Web の患者リストで「一括登録」を押してください）。")
        return
    if not count:
        print("保存したファイルがないので、問診 Web は開きませんでした。")
        return
    try:
        os.startfile(bulk_url(url))  # 既定のブラウザで開く
    except OSError as e:
        print(f"※ ブラウザで問診 Web を開けませんでした（{type(e).__name__}）。"
              "問診 Web の患者リストで「一括登録」を押してください。")
        return
    print("問診 Web をブラウザで開きました。一括登録が自動で始まります（終わったら結果を確かめてください）。")


def run_app():
    """main を動かし、思わぬエラーも受け止めて残す（黒い画面がないので、ここで受けないと何も見えない）。"""
    try:
        return main()
    except KeyboardInterrupt:  # 終わり際に届いた中止の知らせ
        print("\n中止しました。")
        return 1
    except SystemExit:
        raise
    except BaseException as e:  # noqa: BLE001
        log_error(type(e), e.__traceback__)
        text = f"思わぬエラーで止まりました（{type(e).__name__}）。{ERROR_LOG} に記録しました。"
        print(f"※ {text}")
        if UI is None or not UI.thread.is_alive():
            message_box(text)
        return 1
    finally:
        if UI is not None:
            UI.finish()  # 結果を読めるように、ウィンドウが閉じられるまで待つ


if __name__ == "__main__":
    sys.exit(run_app())
