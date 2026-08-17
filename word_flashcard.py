# -*- coding: utf-8 -*-
"""
word_flashcard.py
------------------
一个置顶悬浮的单词记忆小窗口（无边框）。

功能：
1. 置顶悬浮窗口（无系统标题栏），展示当前单词的 序号 / 单词 / 中文释义 / 英文释义 / 例句
2. 首次运行（或找不到 sqlite db 文件）时，自动从 xlsx 词表读取数据并写入 sqlite
3. 四个按钮：
   - <- previous   上一个单词
   - search        调用浏览器百度网页搜索当前单词
   - [★] add to list   把当前单词加入"生词本"表，方便复习
   - next ->       下一个单词
4. 造句框：目前留空，预留 generate_sentence() 函数，以后接入造句功能时只需实现该函数即可
5. 英文释义过长时可用鼠标滚轮上下滚动查看，不影响下方按钮点击（释义区域固定高度、内部滚动）
6. 记忆当前浏览进度：每次切换单词都会把当前单词 id 写入 sqlite 的 progress 表，
   下次打开程序时自动从上次看到的单词继续显示
7. 无边框窗口：
   - 可以按住窗口空白处拖动
   - 右上角有一个小的 "×" 关闭按钮
   - 也可以按 Esc 键关闭
8. 编号跳转：点击左上角的编号可以进入编辑状态，输入编号后按回车即可跳转到
   该编号对应的单词；如果输入的不是数字，或者编号在词库里不存在，按回车
   不会有任何反应（既不跳转，也不报错）

依赖：
    pip install openpyxl
    （tkinter / sqlite3 为 Python 自带，无需额外安装）

使用方法：
    1. 把 word_translate.xlsx 放在本脚本同一目录下（或修改下面 XLSX_PATH）
    2. 运行： python word_flashcard.py
    3. 首次运行会自动生成 words.db（存放全部单词、生词本、浏览进度）
"""

import os
import sqlite3
import webbrowser
import tkinter as tk
from tkinter import font as tkfont
from tkinter import messagebox

# ========================== 配置区 ==========================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 数据源 xlsx（大写转小写 + 翻译释义已经处理好的那个文件）
XLSX_PATH = os.path.join(BASE_DIR, "word_translate.xlsx")
XLSX_PATH = "./word_translate.xlsx"

# sqlite 数据库文件
DB_PATH = os.path.join(BASE_DIR, "words.db")
DB_PATH = "./words.db"

# xlsx 中列的位置（1-based），对应之前生成的表头：
# A=RANK#  B=PoS  C=#WORD  D=中文翻译  E=英文释义  F=TOTAL ...
COL_RANK = 1
COL_POS = 2
COL_WORD = 3
COL_TRANSLATION = 4
COL_DEFINITION = 5

# 悬浮窗大小与位置（右上角，留出一点边距）
WIN_WIDTH = 460
WIN_HEIGHT = 300
WIN_MARGIN_TOP = 10
WIN_MARGIN_RIGHT = 10

# 用于记录浏览进度的固定行 id（progress 表只有一行）
PROGRESS_ROW_ID = 1


# ========================== 数据库初始化 ==========================

def db_exists():
    return os.path.exists(DB_PATH)


def import_from_xlsx(conn):
    """从 xlsx 读取词表数据，写入 sqlite 的 words 表。"""
    try:
        import openpyxl
    except ImportError:
        raise RuntimeError(
            "缺少 openpyxl 库，请先执行: pip install openpyxl"
        )

    if not os.path.exists(XLSX_PATH):
        raise FileNotFoundError(
            f"找不到数据源文件: {XLSX_PATH}\n"
            f"请把 word_translate.xlsx 放到脚本同目录下，或修改脚本里的 XLSX_PATH。"
        )

    wb = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)
    ws = wb.active

    cur = conn.cursor()
    rows_to_insert = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if row is None:
            continue
        word = row[COL_WORD - 1]
        if word is None or str(word).strip() == "":
            continue

        rank = row[COL_RANK - 1]
        pos = row[COL_POS - 1]
        translation = row[COL_TRANSLATION - 1]
        definition = row[COL_DEFINITION - 1]

        rows_to_insert.append((
            int(rank) if rank is not None else i - 1,
            str(pos).strip() if pos else "",
            str(word).strip(),
            str(translation).strip() if translation else "",
            str(definition).strip() if definition else "",
        ))

    cur.executemany(
        """INSERT INTO words (rank, pos, word, translation, definition)
           VALUES (?, ?, ?, ?, ?)""",
        rows_to_insert,
    )
    conn.commit()
    wb.close()
    print(f"[初始化] 已从 xlsx 导入 {len(rows_to_insert)} 个单词到数据库。")


def init_db():
    """
    数据库初始化：
    - 如果 words.db 不存在，创建表结构，并从 xlsx 导入数据
    - 如果已存在，直接连接使用
    """
    first_time = not db_exists()

    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    # 主词表
    cur.execute("""
        CREATE TABLE IF NOT EXISTS words (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            rank INTEGER,
            pos TEXT,
            word TEXT,
            translation TEXT,
            definition TEXT
        )
    """)

    # 生词本（"add to list" 加入的单词）
    cur.execute("""
        CREATE TABLE IF NOT EXISTS favorites (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            word_id INTEGER,
            word TEXT UNIQUE,
            translation TEXT,
            definition TEXT,
            added_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # 浏览进度（只存一行：最近看到哪个单词的 id）
    cur.execute("""
        CREATE TABLE IF NOT EXISTS progress (
            id INTEGER PRIMARY KEY,
            current_word_id INTEGER,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()

    # 首次运行 / words 表为空 -> 从 xlsx 导入
    cur.execute("SELECT COUNT(*) FROM words")
    count = cur.fetchone()[0]
    if first_time or count == 0:
        import_from_xlsx(conn)

    return conn


def load_last_word_id(conn):
    """读取上次浏览到的单词 id，没有记录则返回 None。"""
    cur = conn.cursor()
    cur.execute("SELECT current_word_id FROM progress WHERE id = ?", (PROGRESS_ROW_ID,))
    row = cur.fetchone()
    return row[0] if row else None


def save_progress(conn, word_id):
    """把当前浏览到的单词 id 写入 progress 表（覆盖式保存，只保留最新一条）。"""
    cur = conn.cursor()
    cur.execute(
        """INSERT INTO progress (id, current_word_id, updated_at)
           VALUES (?, ?, CURRENT_TIMESTAMP)
           ON CONFLICT(id) DO UPDATE SET
               current_word_id = excluded.current_word_id,
               updated_at = excluded.updated_at""",
        (PROGRESS_ROW_ID, word_id),
    )
    conn.commit()


# ========================== 造句功能（预留） ==========================

def generate_sentence(word):
    """
    根据单词生成一个例句。
    TODO: 目前还没有接入造句方法，先返回空字符串。
    以后接入（例如调用某个 API 或本地模型）时，只需要在这里实现，
    返回一个字符串即可，UI 部分不需要改动。
    """
    return ""


# ========================== 主窗口 ==========================

class FlashcardApp:
    def __init__(self, conn):
        self.conn = conn
        self.cur = conn.cursor()

        # 加载全部单词 id 列表，按 rank 排序，用于 previous/next 导航
        self.cur.execute("SELECT id FROM words ORDER BY rank ASC, id ASC")
        self.word_ids = [r[0] for r in self.cur.fetchall()]

        if not self.word_ids:
            messagebox.showerror("错误", "词库为空，请检查 xlsx 数据源。")
            raise SystemExit(1)

        # 从上次浏览进度恢复起始位置
        last_word_id = load_last_word_id(conn)
        if last_word_id is not None and last_word_id in self.word_ids:
            self.index = self.word_ids.index(last_word_id)
        else:
            self.index = 0

        self.root = tk.Tk()
        self._build_window()
        self._build_widgets()
        self._bind_drag_and_shortcuts()
        self._load_word()

    # ---------- 窗口本身：置顶、无边框、定位到右上角 ----------
    def _build_window(self):
        self.root.overrideredirect(True)      # 去掉系统标题栏 -> 无边框
        self.root.attributes("-topmost", True)  # 始终置顶
        self.root.resizable(False, False)

        screen_w = self.root.winfo_screenwidth()
        x = screen_w - WIN_WIDTH - WIN_MARGIN_RIGHT
        y = WIN_MARGIN_TOP
        self.root.geometry(f"{WIN_WIDTH}x{WIN_HEIGHT}+{x}+{y}")

        self.root.configure(bg="black")

    # ---------- 拖动窗口 + 快捷键关闭 ----------
    def _bind_drag_and_shortcuts(self):
        self._drag_offset = (0, 0)

        def start_drag(event):
            self._drag_offset = (event.x, event.y)

        def do_drag(event):
            x = self.root.winfo_pointerx() - self._drag_offset[0]
            y = self.root.winfo_pointery() - self._drag_offset[1]
            self.root.geometry(f"+{x}+{y}")

        # 允许在窗口的空白区域按住拖动（顶部区域 + 整体背景）
        for widget in (self.root, self.drag_bar, self.inner):
            widget.bind("<ButtonPress-1>", start_drag)
            widget.bind("<B1-Motion>", do_drag)

        self.root.bind("<Escape>", lambda e: self.on_close())

    # ---------- 构建控件（还原截图中的布局） ----------
    def _build_widgets(self):
        pad = 2
        outer = tk.Frame(self.root, bg="black")
        outer.pack(fill="both", expand=True, padx=pad, pady=pad)

        self.inner = tk.Frame(outer, bg="white")
        self.inner.pack(fill="both", expand=True)

        word_font = tkfont.Font(family="Arial", size=16)
        small_font = tkfont.Font(family="Arial", size=10)
        rank_font = tkfont.Font(family="Arial", size=10)
        self.rank_font = rank_font  # 供跳转编辑框复用同样的字体

        # ---- 顶部拖动条：放一个小的关闭按钮，其余空白区域可拖动窗口 ----
        self.drag_bar = tk.Frame(self.inner, bg="white", height=18)
        self.drag_bar.pack(fill="x", side="top")
        self.drag_bar.pack_propagate(False)

        close_btn = tk.Label(self.drag_bar, text="\u00d7", bg="white",
                              fg="black", font=tkfont.Font(size=12, weight="bold"),
                              cursor="hand2")
        close_btn.pack(side="right", padx=4)
        close_btn.bind("<Button-1>", lambda e: self.on_close())

        # ---- 顶部区域：左边 序号+单词+中文释义，右边 英文释义（可滚动）----
        top_frame = tk.Frame(self.inner, bg="white", height=170)
        top_frame.pack(fill="x", padx=8, pady=(2, 4))
        top_frame.pack_propagate(False)

        left_col = tk.Frame(top_frame, bg="white", width=160)
        left_col.pack(side="left", fill="y", anchor="n")
        left_col.pack_propagate(False)

        right_col = tk.Frame(top_frame, bg="white")
        right_col.pack(side="left", fill="both", expand=True, anchor="n", padx=(10, 0))

        # 序号：放在一个小容器里，点击后可在原地切换成输入框进行跳转编辑
        rank_container = tk.Frame(left_col, bg="white")
        rank_container.pack(anchor="w")

        self.rank_label = tk.Label(rank_container, text="", font=rank_font,
                                    bg="white", anchor="w", justify="left",
                                    cursor="hand2")
        self.rank_label.pack(anchor="w")
        self.rank_label.bind("<Button-1>", lambda e: self._start_rank_edit())

        self.rank_container = rank_container
        self.rank_entry = None  # 编辑态输入框，编辑时才创建

        self.word_label = tk.Label(left_col, text="", font=word_font,
                                    bg="white", anchor="center", justify="center")
        self.word_label.pack(anchor="center", pady=(6, 2))

        # 中文释义：同样用 Text 控件，超出固定高度可用鼠标滚轮滚动
        trans_container = tk.Frame(left_col, bg="white", height=70)
        trans_container.pack(fill="x", anchor="w")
        trans_container.pack_propagate(False)

        self.translation_text = tk.Text(
            trans_container, font=small_font, bg="white", bd=0,
            wrap="word", relief="flat",
            state="disabled", cursor="arrow",
            padx=0, pady=0,
        )
        self.translation_text.pack(fill="both", expand=True)

        def on_translation_wheel(event):
            self.translation_text.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"

        self.translation_text.bind("<MouseWheel>", on_translation_wheel)
        trans_container.bind("<MouseWheel>", on_translation_wheel)

        # 英文释义：用 Text 控件 + 滚动条，可鼠标滚轮滚动，长文本不撑开窗口
        def_container = tk.Frame(right_col, bg="white")
        def_container.pack(fill="both", expand=True)

        def_scrollbar = tk.Scrollbar(def_container, orient="vertical")
        def_scrollbar.pack(side="right", fill="y")

        self.definition_text = tk.Text(
            def_container, font=small_font, bg="white", bd=0,
            wrap="word", relief="flat",
            yscrollcommand=def_scrollbar.set,
            state="disabled", cursor="arrow",
            padx=2, pady=2,
        )
        self.definition_text.pack(side="left", fill="both", expand=True)
        def_scrollbar.config(command=self.definition_text.yview)

        # 鼠标滚轮绑定到释义文本框（Windows 下 event.delta 是 120 的倍数）
        def on_mousewheel(event):
            self.definition_text.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"

        self.definition_text.bind("<MouseWheel>", on_mousewheel)
        def_container.bind("<MouseWheel>", on_mousewheel)

        # ---- 例句框（造句功能预留，目前留空） ----
        sentence_frame = tk.Frame(self.inner, bg="white", highlightbackground="black",
                                   highlightthickness=1, height=44)
        sentence_frame.pack(fill="x", padx=8, pady=(4, 4))
        sentence_frame.pack_propagate(False)

        self.sentence_label = tk.Label(sentence_frame, text="", font=small_font,
                                        bg="white", anchor="center", justify="center",
                                        wraplength=420)
        self.sentence_label.pack(fill="both", expand=True, padx=4, pady=4)

        # ---- 按钮行：<- previous | search | [add] | next -> ----
        btn_frame = tk.Frame(self.inner, bg="white")
        btn_frame.pack(fill="x", side="bottom", padx=8, pady=(0, 6))

        self.prev_btn = tk.Button(btn_frame, text="< previous",
                                   command=self.on_previous)
        self.prev_btn.pack(side="left", fill="x", expand=True, padx=(0, 2))

        self.search_btn = tk.Button(btn_frame, text="search",
                                     command=self.on_search)
        self.search_btn.pack(side="left", fill="x", expand=True, padx=2)

        self.add_btn = tk.Button(btn_frame, text="\u2605",  # ★ 作为 "add to list" 图标
                                  command=self.on_add_to_list, width=3)
        self.add_btn.pack(side="left", padx=2)

        self.next_btn = tk.Button(btn_frame, text="next >",
                                   command=self.on_next)
        self.next_btn.pack(side="left", fill="x", expand=True, padx=(2, 0))

    # ---------- 文本框内容更新（Text 控件需要先解锁再写入再锁定） ----------
    def _set_definition_text(self, text):
        self.definition_text.config(state="normal")
        self.definition_text.delete("1.0", "end")
        self.definition_text.insert("1.0", text or "")
        self.definition_text.config(state="disabled")
        self.definition_text.yview_moveto(0)  # 每次切换单词回到顶部

    def _set_translation_text(self, text):
        self.translation_text.config(state="normal")
        self.translation_text.delete("1.0", "end")
        self.translation_text.insert("1.0", text or "")
        self.translation_text.config(state="disabled")
        self.translation_text.yview_moveto(0)  # 每次切换单词回到顶部

    # ---------- 数据加载 / 刷新界面 ----------
    def _load_word(self):
        word_id = self.word_ids[self.index]
        self.cur.execute(
            "SELECT rank, pos, word, translation, definition FROM words WHERE id = ?",
            (word_id,),
        )
        row = self.cur.fetchone()
        if row is None:
            return

        rank, pos, word, translation, definition = row

        self.current_word = word
        self.current_translation = translation
        self.current_definition = definition

        self.rank_label.config(text=str(rank) if rank is not None else "")
        self.word_label.config(text=word)
        self._set_translation_text(translation or "")
        self._set_definition_text(definition or "")

        sentence = generate_sentence(word)
        self.sentence_label.config(text=sentence)

        # 记忆当前浏览进度
        save_progress(self.conn, word_id)

    # ---------- 编号跳转（点击编号进入编辑，回车跳转） ----------
    def _start_rank_edit(self):
        if self.rank_entry is not None:
            return  # 已处于编辑态，不重复创建

        current_rank_text = self.rank_label.cget("text")

        self.rank_label.pack_forget()

        self.rank_entry = tk.Entry(self.rank_container, font=self.rank_font,
                                    width=6, justify="left")
        self.rank_entry.pack(anchor="w")
        self.rank_entry.insert(0, current_rank_text)
        self.rank_entry.select_range(0, "end")
        self.rank_entry.focus_set()

        self.rank_entry.bind("<Return>", lambda e: self._try_jump_rank())
        self.rank_entry.bind("<Escape>", lambda e: self._cancel_rank_edit())
        self.rank_entry.bind("<FocusOut>", lambda e: self._cancel_rank_edit())

    def _cancel_rank_edit(self):
        """退出编辑态，不做任何跳转，恢复原来的编号显示。"""
        entry = self.rank_entry
        if entry is not None:
            self.rank_entry = None  # 先置空，避免 destroy 触发的 FocusOut 重入
            entry.destroy()
        self.rank_label.pack(anchor="w")

    def _try_jump_rank(self):
        """
        校验编号输入：
        - 必须是纯数字
        - 必须能在词库里找到对应编号的单词
        任何一项不满足，都不做任何反应（保持编辑框原样，不跳转）。
        """
        if self.rank_entry is None:
            return
        text = self.rank_entry.get().strip()

        if not text.isdigit():
            return  # 不是数字，没有反应

        target_rank = int(text)
        self.cur.execute("SELECT id FROM words WHERE rank = ? LIMIT 1", (target_rank,))
        row = self.cur.fetchone()
        if row is None:
            return  # 编号不存在 / 超出范围，没有反应

        word_id = row[0]
        if word_id not in self.word_ids:
            return

        self.index = self.word_ids.index(word_id)
        self._cancel_rank_edit()
        self._load_word()

    # ---------- 按钮回调 ----------
    def on_previous(self):
        if self.index > 0:
            self.index -= 1
            self._load_word()

    def on_next(self):
        if self.index < len(self.word_ids) - 1:
            self.index += 1
            self._load_word()

    def on_search(self):
        """调用浏览器进行百度网页搜索当前单词。"""
        word = getattr(self, "current_word", "")
        if not word:
            return
        url = f"https://www.baidu.com/s?wd={word}"
        webbrowser.open(url)

    def on_add_to_list(self):
        """把当前单词加入生词本（favorites 表），已存在则忽略。"""
        word_id = self.word_ids[self.index]
        word = self.current_word
        translation = self.current_translation
        definition = self.current_definition

        try:
            self.cur.execute(
                """INSERT OR IGNORE INTO favorites
                   (word_id, word, translation, definition)
                   VALUES (?, ?, ?, ?)""",
                (word_id, word, translation, definition),
            )
            self.conn.commit()
        except sqlite3.Error as e:
            messagebox.showerror("写入失败", str(e))
            return

        # 简单反馈：短暂改变按钮文字
        original = self.add_btn.cget("text")
        self.add_btn.config(text="\u2713")  # ✓
        self.root.after(600, lambda: self.add_btn.config(text=original))

    def on_close(self):
        """关闭前保存当前浏览进度。"""
        word_id = self.word_ids[self.index]
        save_progress(self.conn, word_id)
        self.root.destroy()

    def run(self):
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.mainloop()


# ========================== 入口 ==========================

def main():
    conn = init_db()
    app = FlashcardApp(conn)
    app.run()
    conn.close()


if __name__ == "__main__":
    main()