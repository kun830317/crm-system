#!/usr/bin/env python3
"""
♟️ 西洋棋學習分析助手
- 自動偵測剪貼板 FEN / PGN
- Stockfish 引擎分析最佳走法
- 中文戰術、策略解說
- 邊玩邊學
"""

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
import chess
import chess.engine
import chess.pgn
import threading
import time
import io
import sys
import os
import subprocess
import platform
import queue
import re
from pathlib import Path

# ─────────────── 棋子符號 ───────────────
UNICODE = {
    (chess.KING,   chess.WHITE): '♔', (chess.QUEEN,  chess.WHITE): '♕',
    (chess.ROOK,   chess.WHITE): '♖', (chess.BISHOP, chess.WHITE): '♗',
    (chess.KNIGHT, chess.WHITE): '♘', (chess.PAWN,   chess.WHITE): '♙',
    (chess.KING,   chess.BLACK): '♚', (chess.QUEEN,  chess.BLACK): '♛',
    (chess.ROOK,   chess.BLACK): '♜', (chess.BISHOP, chess.BLACK): '♝',
    (chess.KNIGHT, chess.BLACK): '♞', (chess.PAWN,   chess.BLACK): '♟',
}

ZH_PIECE = {
    chess.KING: '王', chess.QUEEN: '后', chess.ROOK: '車',
    chess.BISHOP: '象', chess.KNIGHT: '馬', chess.PAWN: '兵'
}
ZH_COLOR = {chess.WHITE: '白方', chess.BLACK: '黑方'}

# 顏色主題 (Catppuccin Mocha)
C = {
    'bg':      '#1e1e2e',
    'surface': '#313244',
    'overlay': '#45475a',
    'text':    '#cdd6f4',
    'subtext': '#7f849c',
    'green':   '#a6e3a1',
    'red':     '#f38ba8',
    'yellow':  '#f9e2af',
    'blue':    '#89b4fa',
    'mauve':   '#cba6f7',
    'teal':    '#94e2d5',
    'lboard':  '#F0D9B5',
    'dboard':  '#B58863',
    'sel':     '#F6F669',
    'lastmv':  '#CDD26A',
    'bestmv':  '#7FC97F',
}


# ═══════════════════════════════════════════════════
#  棋盤 Canvas Widget
# ═══════════════════════════════════════════════════
class ChessBoard(tk.Canvas):
    SZ = 56  # square size

    def __init__(self, parent, **kwargs):
        size = self.SZ * 8
        super().__init__(parent, width=size, height=size,
                         bg=C['bg'], highlightthickness=0, **kwargs)
        self.board     = chess.Board()
        self.flipped   = False
        self.last_move = None
        self.best_move = None
        self.selected  = None
        self.bind('<Button-1>', self._click)
        self.draw()

    def _sq(self, x, y):
        col = x // self.SZ
        row = 7 - (y // self.SZ)
        if self.flipped:
            col, row = 7 - col, 7 - row
        if 0 <= col <= 7 and 0 <= row <= 7:
            return chess.square(col, row)
        return None

    def _click(self, e):
        sq = self._sq(e.x, e.y)
        if sq is not None:
            self.selected = sq
            self.draw()

    def draw(self):
        self.delete('all')
        sz = self.SZ
        for rank in range(8):
            for file in range(8):
                sq = chess.square(file, rank)
                cx = (7 - file if self.flipped else file) * sz
                cy = (rank if self.flipped else 7 - rank) * sz

                # square color
                base = C['lboard'] if (file + rank) % 2 == 1 else C['dboard']
                color = base
                if self.last_move and sq in (self.last_move.from_square, self.last_move.to_square):
                    color = C['lastmv']
                if self.best_move and sq in (self.best_move.from_square, self.best_move.to_square):
                    color = C['bestmv']
                if self.selected == sq:
                    color = C['sel']

                self.create_rectangle(cx, cy, cx + sz, cy + sz, fill=color, outline='')

                # piece
                piece = self.board.piece_at(sq)
                if piece:
                    sym  = UNICODE[(piece.piece_type, piece.color)]
                    fill = '#ffffff' if piece.color == chess.WHITE else '#111111'
                    shadow = '#000000' if piece.color == chess.WHITE else '#666666'
                    # shadow
                    self.create_text(cx + sz//2 + 1, cy + sz//2 + 1,
                                     text=sym, font=('Segoe UI Symbol', sz // 2, 'bold'),
                                     fill=shadow)
                    self.create_text(cx + sz//2, cy + sz//2,
                                     text=sym, font=('Segoe UI Symbol', sz // 2, 'bold'),
                                     fill=fill)

        # coordinates
        for i in range(8):
            # rank numbers (left edge)
            rank_num = str(i + 1 if self.flipped else 8 - i)
            sq_color = C['lboard'] if i % 2 == 0 else C['dboard']
            self.create_text(3, i * sz + 4, text=rank_num,
                             font=('Arial', 8), fill=sq_color, anchor='nw')
            # file letters (bottom edge)
            file_idx = 7 - i if self.flipped else i
            file_char = chr(ord('a') + file_idx)
            sq_color2 = C['dboard'] if i % 2 == 0 else C['lboard']
            self.create_text(i * sz + sz - 4, 8 * sz - 2,
                             text=file_char, font=('Arial', 8),
                             fill=sq_color2, anchor='se')

    def load(self, board):
        self.board = board.copy()
        self.selected = None
        self.draw()


# ═══════════════════════════════════════════════════
#  中文解說引擎
# ═══════════════════════════════════════════════════
class Explainer:

    def explain(self, board: chess.Board, move: chess.Move, engine_info=None) -> str:
        piece = board.piece_at(move.from_square)
        if not piece:
            return "無法識別此步。"

        pn   = ZH_PIECE[piece.piece_type]
        cn   = ZH_COLOR[piece.color]
        frm  = chess.square_name(move.from_square)
        to   = chess.square_name(move.to_square)
        cap  = board.piece_at(move.to_square)

        after = board.copy()
        after.push(move)

        parts = []

        # ── 步法描述
        if board.is_castling(move):
            side = '王翼(短)' if chess.square_file(move.to_square) > chess.square_file(move.from_square) else '后翼(長)'
            parts.append(f"🏰 **{cn} {side}易位**\n王移向更安全的角落，同時將角落的車啟動至中線——一舉兩得！")
        elif board.is_en_passant(move):
            parts.append(f"⚡ **過路兵（En Passant）**\n對方的兵剛走兩格，我方趁機以特殊規則吃掉它！此機會僅在對方走完後的下一步有效。")
        elif move.promotion:
            pp = ZH_PIECE[move.promotion]
            parts.append(f"👑 **兵的升變 → {pp}**\n兵走到對方底線後升變！通常升后（后）是最強選擇，可大幅改變局面。")
        elif cap:
            cn2 = ZH_PIECE[cap.piece_type]
            parts.append(f"⚔️ **{cn}的{pn}**（{frm}）吃掉對方在 {to} 的**{cn2}**")
        else:
            parts.append(f"♟ **{cn}的{pn}** 從 {frm} → {to}")

        # ── 將軍 / 將死
        if after.is_checkmate():
            parts.append("🏆 **將死！** 這是制勝一步，對方無路可逃！")
        elif after.is_check():
            parts.append("⚠️ **將軍！** 對方的王受到攻擊，必須立刻應對（逃跑、擋駕或吃子）。")

        # ── 戰術偵測
        parts += self._tactics(board, move, after, piece)

        # ── 策略解說
        parts += self._strategy(board, move, after, piece)

        # ── 引擎評估
        ev = self._eval_text(engine_info)
        if ev:
            parts.append(ev)

        # ── 子力計算提示
        parts.append(self._material(after))

        return '\n\n'.join(p for p in parts if p)

    # ─── 戰術偵測 ───────────────────────────────────
    def _tactics(self, board, move, after, piece):
        results = []
        my_color = piece.color

        # 雙攻（Fork）
        attacked = [
            sq for sq in after.attacks(move.to_square)
            if after.piece_at(sq) and after.piece_at(sq).color != my_color
            and after.piece_at(sq).piece_type in (chess.KING, chess.QUEEN, chess.ROOK, chess.KNIGHT, chess.BISHOP)
        ]
        if len(attacked) >= 2:
            names = '和'.join(ZH_PIECE[after.piece_at(sq).piece_type] for sq in attacked[:3])
            results.append(f"🍴 **戰術：雙攻！**\n這步棋同時威脅對方的 **{names}**。對方只能移走其中一個，另一個就會被吃掉！雙攻是初學者最常用的得子手段。")

        # 牽制（Pin）
        if piece.piece_type in (chess.BISHOP, chess.ROOK, chess.QUEEN):
            pins = self._find_pins(after, move.to_square, my_color)
            results.extend(pins)

        # 過渡手 / 先手
        if after.is_check() and cap_val(board.piece_at(move.to_square)) > 0:
            results.append("⚡ **先手吃子！**\n先將軍，再取回子力，對方必須先應將——精彩的順序！")

        return results

    def _find_pins(self, after, from_sq, my_color):
        results = []
        piece_type = after.piece_at(from_sq)
        if not piece_type:
            return []

        for sq in after.attacks(from_sq):
            p = after.piece_at(sq)
            if not p or p.color == my_color:
                continue
            if p.piece_type == chess.KING:
                continue
            df = chess.square_file(sq) - chess.square_file(from_sq)
            dr = chess.square_rank(sq) - chess.square_rank(from_sq)
            if df: df = df // abs(df)
            if dr: dr = dr // abs(dr)
            nf = chess.square_file(sq) + df
            nr = chess.square_rank(sq) + dr
            if 0 <= nf <= 7 and 0 <= nr <= 7:
                nsq = chess.square(nf, nr)
                np2 = after.piece_at(nsq)
                if np2 and np2.color != my_color and np2.piece_type == chess.KING:
                    results.append(
                        f"📌 **牽制（Pin）！**\n你的棋子牽制住了對方的 **{ZH_PIECE[p.piece_type]}**——因為它後面是**王**！"
                        " 被牽制的棋子若移開，王就會被將軍，所以它動彈不得。"
                    )
        return results

    # ─── 策略解說 ───────────────────────────────────
    def _strategy(self, board, move, after, piece):
        results = []
        to_sq = move.to_square
        f, r = chess.square_file(to_sq), chess.square_rank(to_sq)
        mv_num = board.fullmove_number

        CENTER4  = {chess.D4, chess.E4, chess.D5, chess.E5}
        CENTER16 = {chess.square(cf, cr) for cf in range(2, 6) for cr in range(2, 6)}

        if to_sq in CENTER4:
            results.append("🎯 **中心控制**\n佔據中心四格（d4/e4/d5/e5）是開局首要目標。中心的棋子可以同時控制更多格子、靈活支援各翼。")
        elif to_sq in CENTER16:
            results.append("🎯 **擴展中心影響力**\n控制擴展中心，為後續發展創造更多空間。")

        if mv_num <= 12 and piece.piece_type in (chess.KNIGHT, chess.BISHOP):
            results.append("🌟 **發展輕子**\n開局階段儘快發展馬和象！未發展的棋子無法參與戰鬥，盡早讓它們進入戰場並保護中心。")

        if mv_num <= 15 and piece.piece_type == chess.KING and not board.is_castling(move):
            results.append("⚠️ **王的安全警示**\n開局和中局盡量不要隨意移動王。若還沒易位，現在是考慮易位的時機！")

        if piece.piece_type == chess.PAWN:
            # 孤兵
            pf = chess.square_file(to_sq)
            has_friend = any(
                after.piece_at(chess.square(af, ar))
                and after.piece_at(chess.square(af, ar)).piece_type == chess.PAWN
                and after.piece_at(chess.square(af, ar)).color == piece.color
                for af in [pf - 1, pf + 1] if 0 <= af <= 7
                for ar in range(8)
            )
            if not has_friend:
                results.append("💡 **孤兵提示**\n此兵可能形成孤兵（旁邊沒有己方兵的支援）。孤兵在殘局中難以推進或防守，盡量避免。")

            # 通路兵
            opponent = chess.BLACK if piece.color == chess.WHITE else chess.WHITE
            blocked = any(
                after.piece_at(chess.square(pf, pr))
                and after.piece_at(chess.square(pf, pr)).piece_type == chess.PAWN
                and after.piece_at(chess.square(pf, pr)).color == opponent
                for pr in range(r + 1, 8) if piece.color == chess.WHITE
            ) or any(
                after.piece_at(chess.square(pf, pr))
                and after.piece_at(chess.square(pf, pr)).piece_type == chess.PAWN
                and after.piece_at(chess.square(pf, pr)).color == opponent
                for pr in range(0, r) if piece.color == chess.BLACK
            )
            if not blocked:
                results.append("🚀 **通路兵潛力！**\n對方在此列沒有兵阻擋，這可能是一個通路兵！通路兵可以推進升變，是殘局中的巨大威脅。")

        return results

    # ─── 引擎評估 ───────────────────────────────────
    def _eval_text(self, info):
        if not info:
            return ''
        score = info.get('score')
        if not score:
            return ''
        try:
            rel = score.relative
            if rel.is_mate():
                m = rel.mate()
                if m > 0:
                    return f"🏆 **引擎：{m}步將殺！** 這是決定性一步！"
                else:
                    return f"⚠️ **引擎：對方{abs(m)}步將殺** 需要立即找到防禦！"
            cp = rel.score()
            if cp is None:
                return ''
            v = cp / 100
            if abs(v) < 0.3:
                return f"⚖️ **引擎評估：均勢**（{v:+.1f}）雙方機會相當。"
            elif v > 0:
                lvl = '微弱' if v < 0.8 else '明顯' if v < 2 else '決定性'
                return f"📈 **引擎評估：白方{lvl}優勢**（{v:+.1f}兵）"
            else:
                lvl = '微弱' if abs(v) < 0.8 else '明顯' if abs(v) < 2 else '決定性'
                return f"📉 **引擎評估：黑方{lvl}優勢**（{v:+.1f}兵）"
        except Exception:
            return ''

    # ─── 子力計算 ───────────────────────────────────
    def _material(self, board):
        vals = {chess.PAWN: 1, chess.KNIGHT: 3, chess.BISHOP: 3,
                chess.ROOK: 5, chess.QUEEN: 9, chess.KING: 0}
        w = b = 0
        for sq in chess.SQUARES:
            p = board.piece_at(sq)
            if p:
                if p.color == chess.WHITE:
                    w += vals[p.piece_type]
                else:
                    b += vals[p.piece_type]
        diff = w - b
        if diff > 0:
            return f"📊 子力：白 {w} vs 黑 {b}（白方多 **{diff}** 分）"
        elif diff < 0:
            return f"📊 子力：白 {w} vs 黑 {b}（黑方多 **{abs(diff)}** 分）"
        else:
            return f"📊 子力：白 {w} vs 黑 {b}（均等）"


def cap_val(piece):
    if not piece:
        return 0
    return {chess.PAWN: 1, chess.KNIGHT: 3, chess.BISHOP: 3,
            chess.ROOK: 5, chess.QUEEN: 9, chess.KING: 0}.get(piece.piece_type, 0)


# ═══════════════════════════════════════════════════
#  Stockfish 管理員
# ═══════════════════════════════════════════════════
class StockfishManager:
    def __init__(self):
        self.engine = None
        self.path   = None

    def find(self):
        candidates = [
            Path.cwd() / 'stockfish.exe',
            Path.cwd() / 'stockfish' / 'stockfish.exe',
            Path(os.environ.get('STOCKFISH_PATH', '')),
            Path('C:/stockfish/stockfish.exe'),
            Path('C:/Program Files/Stockfish/stockfish.exe'),
            Path(os.path.expanduser('~')) / 'stockfish.exe',
        ]
        for p in candidates:
            if p.exists() and p.is_file():
                return str(p)
        # Check PATH
        for cmd in ['stockfish', 'stockfish.exe']:
            try:
                r = subprocess.run(['where' if platform.system() == 'Windows' else 'which', cmd],
                                   capture_output=True, text=True, shell=(platform.system() == 'Windows'))
                if r.returncode == 0:
                    return r.stdout.strip().split('\n')[0].strip()
            except Exception:
                pass
        return None

    def start(self, path=None):
        self.path = path or self.find()
        if not self.path:
            return False, '找不到 Stockfish 執行檔'
        try:
            self.engine = chess.engine.SimpleEngine.popen_uci(self.path)
            # Configure for stronger analysis
            self.engine.configure({'Threads': 2, 'Hash': 128})
            return True, '引擎啟動成功'
        except Exception as e:
            return False, f'引擎啟動失敗：{e}'

    def analyze(self, board, time_limit=2.5, multipv=3):
        if not self.engine or board.is_game_over():
            return []
        try:
            results = self.engine.analyse(board, chess.engine.Limit(time=time_limit), multipv=multipv)
            return results if isinstance(results, list) else [results]
        except Exception as e:
            print(f'Analysis error: {e}')
            return []

    def stop(self):
        if self.engine:
            try:
                self.engine.quit()
            except Exception:
                pass
            self.engine = None


# ═══════════════════════════════════════════════════
#  剪貼板監控
# ═══════════════════════════════════════════════════
class ClipboardMonitor:
    # Matches standard FEN strings
    FEN_RE = re.compile(
        r'(?:[rnbqkpRNBQKP1-8]{1,8}/){7}[rnbqkpRNBQKP1-8]{1,8}'
        r'\s+[wb]\s+[KQkq\-]+\s+[a-h1-8\-]+(?:\s+\d+\s+\d+)?'
    )

    def __init__(self, callback, root):
        self.callback = callback
        self.root     = root
        self.last     = None
        self.running  = False

    def start(self):
        self.running = True
        threading.Thread(target=self._loop, daemon=True).start()

    def stop(self):
        self.running = False

    def _loop(self):
        while self.running:
            try:
                text = self.root.clipboard_get()
                if text and text != self.last:
                    m = self.FEN_RE.search(text)
                    if m:
                        fen = m.group()
                        self.last = text
                        try:
                            board = chess.Board(fen)
                            self.root.after(0, lambda f=fen, b=board: self.callback(f, b))
                        except ValueError:
                            pass
            except Exception:
                pass
            time.sleep(0.6)


# ═══════════════════════════════════════════════════
#  主應用程式
# ═══════════════════════════════════════════════════
class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title('♟️ 西洋棋學習分析助手')
        self.root.configure(bg=C['bg'])
        self.root.resizable(True, True)

        self.board       = chess.Board()
        self.stockfish   = StockfishManager()
        self.explainer   = Explainer()
        self.analyzing   = False
        self.auto_var    = tk.BooleanVar(value=True)
        self.clip_var    = tk.BooleanVar(value=True)
        self._best_infos = []   # cached analysis results
        self._clip_mon   = None

        self._build_ui()
        self._start_engine()
        self._start_clip()
        self.root.protocol('WM_DELETE_WINDOW', self._quit)
        self.root.minsize(980, 680)

    # ─── UI Construction ───────────────────────────
    def _build_ui(self):
        self.root.columnconfigure(0, weight=0, minsize=490)
        self.root.columnconfigure(1, weight=1)
        self.root.rowconfigure(0, weight=1)

        self._build_left()
        self._build_right()

    def _build_left(self):
        lf = tk.Frame(self.root, bg=C['bg'], padx=12, pady=12)
        lf.grid(row=0, column=0, sticky='nsew')

        # Title
        tk.Label(lf, text='♟️  西洋棋學習分析助手',
                 bg=C['bg'], fg=C['mauve'], font=('Arial', 15, 'bold')).pack(pady=(0, 10))

        # Board
        bf = tk.Frame(lf, bg=C['surface'], padx=4, pady=4)
        bf.pack()
        self.cb = ChessBoard(bf)
        self.cb.pack()

        # Turn label
        self.turn_lbl = tk.Label(lf, text='輪到：白方 ●',
                                  bg=C['bg'], fg=C['green'], font=('Arial', 11, 'bold'))
        self.turn_lbl.pack(pady=6)

        # Navigation buttons
        nf = tk.Frame(lf, bg=C['bg'])
        nf.pack(fill='x')
        bkw = {'bg': C['surface'], 'fg': C['text'], 'relief': 'flat',
               'font': ('Arial', 9), 'padx': 8, 'pady': 5, 'cursor': 'hand2',
               'activebackground': C['overlay'], 'activeforeground': C['text']}
        for txt, cmd in [('⏮', self._go_start), ('◀ 上一步', self._go_back),
                         ('翻轉棋盤', self._flip), ('重新開始', self._new_game)]:
            tk.Button(nf, text=txt, command=cmd, **bkw).pack(side='left', padx=2)

        # Analyze button (prominent)
        tk.Button(lf, text='📊  立即分析當前局面', command=self._analyze,
                  bg=C['blue'], fg=C['bg'], relief='flat',
                  font=('Arial', 10, 'bold'), padx=10, pady=7, cursor='hand2',
                  activebackground=C['mauve']).pack(fill='x', pady=8)

        # FEN input
        fen_lf = tk.LabelFrame(lf, text='  FEN / PGN 輸入  ',
                                bg=C['bg'], fg=C['subtext'], font=('Arial', 9),
                                relief='groove', bd=1)
        fen_lf.pack(fill='x', pady=4)

        tk.Label(fen_lf, text='FEN:', bg=C['bg'], fg=C['subtext'],
                 font=('Arial', 9)).pack(anchor='w', padx=6, pady=(4, 0))
        fen_row = tk.Frame(fen_lf, bg=C['bg'])
        fen_row.pack(fill='x', padx=6, pady=2)
        self.fen_e = tk.Entry(fen_row, bg=C['surface'], fg=C['text'],
                              insertbackground='white', relief='flat',
                              font=('Consolas', 8))
        self.fen_e.pack(side='left', fill='x', expand=True)
        self.fen_e.insert(0, chess.STARTING_FEN)
        self.fen_e.bind('<Return>', lambda e: self._load_fen())
        tk.Button(fen_row, text='載入', command=self._load_fen,
                  bg=C['surface'], fg=C['text'], relief='flat',
                  font=('Arial', 9), padx=6, cursor='hand2').pack(side='right', padx=(4, 0))

        tk.Label(fen_lf, text='PGN:', bg=C['bg'], fg=C['subtext'],
                 font=('Arial', 9)).pack(anchor='w', padx=6)
        pgn_row = tk.Frame(fen_lf, bg=C['bg'])
        pgn_row.pack(fill='x', padx=6, pady=(0, 6))
        self.pgn_e = tk.Text(pgn_row, bg=C['surface'], fg=C['text'],
                             insertbackground='white', relief='flat',
                             font=('Consolas', 8), height=3, wrap='word')
        self.pgn_e.pack(side='left', fill='x', expand=True)
        pgn_btns = tk.Frame(pgn_row, bg=C['bg'])
        pgn_btns.pack(side='right', padx=(4, 0))
        tk.Button(pgn_btns, text='載入 PGN', command=self._load_pgn,
                  bg=C['surface'], fg=C['text'], relief='flat',
                  font=('Arial', 9), padx=6, cursor='hand2').pack(pady=1)

        # Options
        opt_f = tk.Frame(lf, bg=C['bg'])
        opt_f.pack(fill='x', pady=4)
        ck_style = dict(bg=C['bg'], fg=C['subtext'], selectcolor=C['surface'],
                        activebackground=C['bg'], font=('Arial', 9))
        tk.Checkbutton(opt_f, text='每次更新自動分析', variable=self.auto_var, **ck_style).pack(side='left')
        tk.Checkbutton(opt_f, text='剪貼板自動偵測 FEN', variable=self.clip_var,
                       command=self._toggle_clip, **ck_style).pack(side='left', padx=10)

        # Status bar
        self.status_lbl = tk.Label(lf, text='⚙ 引擎：連接中...',
                                    bg=C['surface'], fg=C['yellow'],
                                    font=('Arial', 8), relief='flat', padx=6, pady=3)
        self.status_lbl.pack(fill='x', pady=(6, 0))

    def _build_right(self):
        rf = tk.Frame(self.root, bg=C['bg'], padx=12, pady=12)
        rf.grid(row=0, column=1, sticky='nsew')
        rf.columnconfigure(0, weight=1)
        rf.rowconfigure(1, weight=0)
        rf.rowconfigure(3, weight=1)
        rf.rowconfigure(5, weight=0)

        # ── Best Moves Section
        tk.Label(rf, text='最佳走法', bg=C['bg'], fg=C['mauve'],
                 font=('Arial', 12, 'bold')).grid(row=0, column=0, sticky='w', pady=(0, 6))

        moves_f = tk.Frame(rf, bg=C['bg'])
        moves_f.grid(row=1, column=0, sticky='ew')
        moves_f.columnconfigure(0, weight=1)

        self.move_slots = []
        for i in range(3):
            slot_f = tk.Frame(moves_f, bg=C['surface'], padx=10, pady=8)
            slot_f.pack(fill='x', pady=3)
            slot_f.columnconfigure(1, weight=1)

            rank_lbl = tk.Label(slot_f, text=f'#{i+1}', bg=C['surface'],
                                 fg=C['subtext'], font=('Arial', 11, 'bold'), width=3)
            rank_lbl.grid(row=0, column=0, rowspan=2, padx=(0, 6))

            move_lbl = tk.Label(slot_f, text='— ', bg=C['surface'],
                                 fg=C['text'], font=('Arial', 13, 'bold'), anchor='w')
            move_lbl.grid(row=0, column=1, sticky='w')

            eval_lbl = tk.Label(slot_f, text='', bg=C['surface'],
                                 fg=C['green'], font=('Arial', 9), anchor='w')
            eval_lbl.grid(row=1, column=1, sticky='w')

            line_lbl = tk.Label(slot_f, text='', bg=C['surface'],
                                 fg=C['subtext'], font=('Consolas', 8), anchor='w', wraplength=300)
            line_lbl.grid(row=2, column=1, sticky='w')

            slot_data = {'frame': slot_f, 'move': move_lbl, 'eval': eval_lbl,
                         'line': line_lbl, 'obj': None, 'info': None}
            self.move_slots.append(slot_data)

            def make_handlers(idx, f):
                def click(e): self._select_move(idx)
                def enter(e): f.configure(bg=C['overlay'])
                def leave(e): f.configure(bg=C['surface'])
                return click, enter, leave

            clk, ent, lv = make_handlers(i, slot_f)
            for w in (slot_f, rank_lbl, move_lbl, eval_lbl, line_lbl):
                w.bind('<Button-1>', clk)
                w.bind('<Enter>', ent)
                w.bind('<Leave>', lv)

        # ── Explanation Section
        tk.Label(rf, text='學習解說', bg=C['bg'], fg=C['mauve'],
                 font=('Arial', 12, 'bold')).grid(row=2, column=0, sticky='w', pady=(14, 6))

        self.exp_txt = scrolledtext.ScrolledText(
            rf, bg=C['surface'], fg=C['text'],
            font=('Arial', 10), relief='flat',
            wrap='word', padx=12, pady=12,
            insertbackground='white'
        )
        self.exp_txt.grid(row=3, column=0, sticky='nsew')

        # Text tags
        self.exp_txt.tag_configure('bold',   font=('Arial', 10, 'bold'))
        self.exp_txt.tag_configure('header', font=('Arial', 11, 'bold'), foreground=C['mauve'])
        self.exp_txt.tag_configure('green',  foreground=C['green'])
        self.exp_txt.tag_configure('yellow', foreground=C['yellow'])
        self.exp_txt.tag_configure('red',    foreground=C['red'])

        # ── Move History
        tk.Label(rf, text='走棋記錄', bg=C['bg'], fg=C['mauve'],
                 font=('Arial', 10, 'bold')).grid(row=4, column=0, sticky='w', pady=(12, 4))

        self.hist_txt = tk.Text(rf, bg=C['surface'], fg=C['subtext'],
                                 font=('Consolas', 9), height=3, relief='flat',
                                 wrap='word', state='disabled')
        self.hist_txt.grid(row=5, column=0, sticky='ew')

        self._show_welcome()

    # ─── Engine Setup ───────────────────────────────
    def _start_engine(self):
        def task():
            ok, msg = self.stockfish.start()
            self.root.after(0, lambda: self._on_engine(ok, msg))

        threading.Thread(target=task, daemon=True).start()

    def _on_engine(self, ok, msg):
        if ok:
            self.status_lbl.configure(text='✓ 引擎：Stockfish 已連接', fg=C['green'])
        else:
            self.status_lbl.configure(text='✗ 引擎未連接（請安裝 Stockfish）', fg=C['red'])
            self._show_engine_help()

    # ─── Clipboard ──────────────────────────────────
    def _start_clip(self):
        if self.clip_var.get():
            self._clip_mon = ClipboardMonitor(self._on_clip_fen, self.root)
            self._clip_mon.start()

    def _toggle_clip(self):
        if self.clip_var.get():
            self._start_clip()
        else:
            if self._clip_mon:
                self._clip_mon.stop()
                self._clip_mon = None

    def _on_clip_fen(self, fen, board):
        self._load_board(board, fen, source='📋 剪貼板偵測到棋局 FEN！')

    # ─── Board Loading ──────────────────────────────
    def _load_board(self, board, fen=None, source=''):
        self.board = board.copy()
        self.cb.board = board.copy()
        self.cb.last_move = (board.peek() if board.move_stack else None)
        self.cb.best_move = None
        self.cb.draw()

        if fen:
            self.fen_e.delete(0, 'end')
            self.fen_e.insert(0, fen)

        self._update_turn()
        self._update_history()

        if source:
            self._write_exp(source + '\n\n正在分析...', clear=True)

        if self.auto_var.get():
            self._analyze()

    def _load_fen(self):
        try:
            board = chess.Board(self.fen_e.get().strip())
            self._load_board(board, board.fen())
        except ValueError as e:
            messagebox.showerror('FEN 錯誤', f'無效的 FEN：\n{e}')

    def _load_pgn(self):
        txt = self.pgn_e.get('1.0', 'end').strip()
        if not txt:
            return
        try:
            game = chess.pgn.read_game(io.StringIO(txt))
            if not game:
                raise ValueError('無法解析 PGN')
            b = game.board()
            node = game
            while node.variations:
                node = node.variations[0]
                b.push(node.move)
            self._load_board(b, b.fen())
        except Exception as e:
            messagebox.showerror('PGN 錯誤', str(e))

    # ─── Navigation ─────────────────────────────────
    def _go_back(self):
        if self.board.move_stack:
            self.board.pop()
            self.cb.load(self.board)
            self.cb.last_move = self.board.peek() if self.board.move_stack else None
            self.cb.draw()
            self.fen_e.delete(0, 'end')
            self.fen_e.insert(0, self.board.fen())
            self._update_turn()
            self._update_history()
            if self.auto_var.get():
                self._analyze()

    def _go_start(self):
        while self.board.move_stack:
            self.board.pop()
        self.cb.load(self.board)
        self.cb.last_move = None
        self.cb.best_move = None
        self.cb.draw()
        self.fen_e.delete(0, 'end')
        self.fen_e.insert(0, chess.STARTING_FEN)
        self._update_turn()
        self._update_history()

    def _flip(self):
        self.cb.flipped = not self.cb.flipped
        self.cb.draw()

    def _new_game(self):
        self.board = chess.Board()
        self.cb.load(self.board)
        self.cb.last_move = None
        self.cb.best_move = None
        self.cb.draw()
        self.fen_e.delete(0, 'end')
        self.fen_e.insert(0, chess.STARTING_FEN)
        self.pgn_e.delete('1.0', 'end')
        self._update_turn()
        self._update_history()
        for s in self.move_slots:
            s['move'].configure(text='—')
            s['eval'].configure(text='')
            s['line'].configure(text='')
            s['obj'] = s['info'] = None
        self._show_welcome()

    # ─── Analysis ───────────────────────────────────
    def _analyze(self):
        if self.analyzing:
            return
        if self.board.is_game_over():
            self._show_game_over()
            return

        self.analyzing = True
        for s in self.move_slots:
            s['move'].configure(text='分析中...')
            s['eval'].configure(text='')
            s['line'].configure(text='')

        self._write_exp('🔍 Stockfish 正在分析...', clear=True)
        threading.Thread(target=self._run_analysis, daemon=True).start()

    def _run_analysis(self):
        try:
            if self.stockfish.engine:
                results = self.stockfish.analyze(self.board, time_limit=3.0, multipv=3)
            else:
                results = []
            self.root.after(0, lambda: self._show_results(results))
        finally:
            self.analyzing = False

    def _show_results(self, results):
        self._best_infos = results
        best_move = None

        for i, info in enumerate(results[:3]):
            if i >= len(self.move_slots):
                break
            s   = self.move_slots[i]
            pv  = info.get('pv', [])
            mv  = pv[0] if pv else None
            if not mv:
                continue

            if i == 0:
                best_move = mv

            try:
                san = self.board.san(mv)
            except Exception:
                san = str(mv)

            s['obj']  = mv
            s['info'] = info

            # Eval text
            score = info.get('score')
            eval_str = ''
            eval_col = C['green']
            if score:
                try:
                    rel = score.relative
                    if rel.is_mate():
                        m = rel.mate()
                        eval_str = f"{'殺' if m > 0 else '被殺'} M{abs(m)}"
                        eval_col = C['green'] if m > 0 else C['red']
                    else:
                        cp = rel.score()
                        if cp is not None:
                            v = cp / 100
                            eval_str = f'{v:+.2f}'
                            eval_col = C['green'] if v >= 0 else C['red']
                except Exception:
                    pass

            # Continuation
            line_str = ''
            if len(pv) > 1:
                tmp = self.board.copy()
                tokens = []
                for mv2 in pv[:6]:
                    try:
                        tokens.append(tmp.san(mv2))
                        tmp.push(mv2)
                    except Exception:
                        break
                line_str = ' '.join(tokens)

            s['move'].configure(text=san, fg=C['teal'] if i == 0 else C['text'])
            s['eval'].configure(text=eval_str, fg=eval_col)
            s['line'].configure(text=line_str)

        if best_move:
            self.cb.best_move = best_move
            self.cb.draw()
            explanation = self.explainer.explain(self.board, best_move,
                                                  results[0] if results else None)
            self._display_explanation(best_move, explanation, rank=1)

        if not results:
            self._write_exp(
                '⚠️ Stockfish 未連接，無法提供引擎分析。\n\n'
                '請安裝 Stockfish 並重啟程式。\n'
                '執行 install_stockfish.bat 可自動下載。', clear=True)

    def _select_move(self, idx):
        s = self.move_slots[idx]
        if not s['obj']:
            return
        self.cb.best_move = s['obj']
        self.cb.draw()
        explanation = self.explainer.explain(self.board, s['obj'], s.get('info'))
        self._display_explanation(s['obj'], explanation, rank=idx + 1)

    # ─── Text Display ────────────────────────────────
    def _display_explanation(self, move, text, rank=1):
        try:
            san = self.board.san(move)
        except Exception:
            san = str(move)

        medal = ['🥇', '🥈', '🥉'][rank - 1] if rank <= 3 else f'#{rank}'
        header = f'{medal} 第 {rank} 優先走法：{san}\n{"─" * 36}\n\n'

        self.exp_txt.configure(state='normal')
        self.exp_txt.delete('1.0', 'end')
        self.exp_txt.insert('end', header, 'header')

        # Render **bold** markdown
        parts = text.split('**')
        for i, part in enumerate(parts):
            tag = 'bold' if i % 2 == 1 else ''
            self.exp_txt.insert('end', part, tag)

        self.exp_txt.configure(state='disabled')
        self.exp_txt.see('1.0')

    def _write_exp(self, text, clear=False):
        self.exp_txt.configure(state='normal')
        if clear:
            self.exp_txt.delete('1.0', 'end')
        self.exp_txt.insert('end', text)
        self.exp_txt.configure(state='disabled')

    # ─── Helper UI Updates ───────────────────────────
    def _update_turn(self):
        if self.board.is_checkmate():
            winner = '黑方' if self.board.turn == chess.WHITE else '白方'
            self.turn_lbl.configure(text=f'🏆 {winner} 獲勝！將死！', fg=C['yellow'])
        elif self.board.is_stalemate():
            self.turn_lbl.configure(text='⚖️ 僵局 — 平局！', fg=C['yellow'])
        elif self.board.is_check():
            c = '白方' if self.board.turn == chess.WHITE else '黑方'
            self.turn_lbl.configure(text=f'⚠️ {c} 被將！', fg=C['red'])
        else:
            c = '白方 ●' if self.board.turn == chess.WHITE else '黑方 ●'
            col = C['green'] if self.board.turn == chess.WHITE else C['red']
            self.turn_lbl.configure(text=f'輪到：{c}', fg=col)

    def _update_history(self):
        self.hist_txt.configure(state='normal')
        self.hist_txt.delete('1.0', 'end')
        tmp = chess.Board()
        tokens = []
        for i, mv in enumerate(self.board.move_stack):
            if i % 2 == 0:
                tokens.append(f'{i // 2 + 1}.')
            tokens.append(tmp.san(mv))
            tmp.push(mv)
        self.hist_txt.insert('end', ' '.join(tokens))
        self.hist_txt.configure(state='disabled')
        self.hist_txt.see('end')

    def _show_game_over(self):
        result = self.board.result()
        msgs = {'1-0': '🏆 白方獲勝！', '0-1': '🏆 黑方獲勝！', '1/2-1/2': '⚖️ 平局！'}
        self._write_exp(f'{msgs.get(result, "遊戲結束")} ({result})', clear=True)

    # ─── Welcome / Help ──────────────────────────────
    def _show_welcome(self):
        msg = (
            '歡迎使用西洋棋學習分析助手！\n\n'
            '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n'
            '📋  剪貼板自動偵測（最方便！）\n'
            '    在 chess.com / lichess.org 玩棋時\n'
            '    複製任何 FEN 字串到剪貼板\n'
            '    → 本程式自動偵測並分析！\n\n'
            '🔧  手動輸入\n'
            '    貼上 FEN 或 PGN 點擊「載入」\n\n'
            '📊  分析說明\n'
            '    • 上方顯示前三個最佳走法\n'
            '    • 點擊走法可查看詳細解說\n'
            '    • 解說包含：戰術、策略、子力分析\n\n'
            '💡  如何從 chess.com 複製 FEN\n'
            '    對局中 → 右鍵棋盤 → Copy FEN\n\n'
            '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n'
            '點擊「立即分析」開始學習！'
        )
        self._write_exp(msg, clear=True)

    def _show_engine_help(self):
        msg = (
            '⚠️  需要安裝 Stockfish 引擎\n\n'
            'Stockfish 是全球最強開源西洋棋引擎，\n'
            '免費且完全開放。\n\n'
            '安裝方法（Windows）：\n'
            '  執行 install_stockfish.bat\n'
            '  或手動下載：\n'
            '  https://stockfishchess.org/download/\n\n'
            '  下載後將 stockfish.exe 放在\n'
            '  本程式相同目錄即可。\n\n'
            '安裝後重新啟動本程式。\n\n'
            '即使沒有引擎，程式仍可提供\n'
            '基本戰術和策略解說。'
        )
        self._write_exp(msg, clear=True)

    # ─── Lifecycle ───────────────────────────────────
    def _quit(self):
        if self._clip_mon:
            self._clip_mon.stop()
        self.stockfish.stop()
        self.root.destroy()

    def run(self):
        self.root.mainloop()


# ════════════════════════════════════════════════════
if __name__ == '__main__':
    App().run()
