import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
import sys

def resource_path(relative_path):
    """Get absolute path to resource, works for dev and for PyInstaller"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ─── 디자인 토큰 (Friendly & Accessible) ───────────────────────────────────
BG_COLOR        = "#F0F4F8"   # 배경: 연한 블루그레이
CARD_COLOR      = "#FFFFFF"   # 카드 배경: 순백
PRIMARY_COLOR   = "#5B8DEF"   # 주요 버튼: 부드러운 파란색
PRIMARY_HOVER   = "#4A7ADB"   # 버튼 hover
SECONDARY_COLOR = "#EEF3FF"   # 보조 버튼 배경
HEADER_BG       = "#DDEAF8"   # 헤더 배경: 파스텔 파랑
TEXT_COLOR      = "#2D3A4A"   # 기본 글자 (진한 네이비)
TEXT_MUTED      = "#7A8FA6"   # 보조 글자색
BORDER_COLOR    = "#D0DFF0"   # 테두리색
INPUT_BG        = "#F7FAFF"   # 입력창 배경
ACCENT_GREEN    = "#6CC88A"   # 출력 섹션 강조

FONT_FAMILY = "맑은 고딕"

def get_font(size=11, weight="normal"):
    for face in ("Pretendard", "Pretendard Variable", "맑은 고딕", "Arial"):
        try:
            f = tk.font.Font(family=face, size=size, weight=weight)
            if f.actual("family").lower().startswith(face[:4].lower()):
                return (face, size, weight) if weight != "normal" else (face, size)
        except Exception:
            pass
    return ("맑은 고딕", size, weight) if weight != "normal" else ("맑은 고딕", size)

# ─── 둥근 버튼 헬퍼 ─────────────────────────────────────────────────────────
class RoundedButton(tk.Canvas):
    """Canvas 기반 둥근 모서리 버튼"""
    def __init__(self, parent, text, command=None, width=200, height=42,
                 radius=20, bg_color=PRIMARY_COLOR, fg_color="#FFFFFF",
                 hover_color=PRIMARY_HOVER, font_spec=None, **kwargs):
        super().__init__(parent, width=width, height=height,
                         bg=parent.cget("bg"), highlightthickness=0, **kwargs)
        self.command = command
        self.bg_color = bg_color
        self.hover_color = hover_color
        self.fg_color = fg_color
        self.radius = radius
        self.width = width
        self.height = height
        self.text = text
        self.font_spec = font_spec or ("맑은 고딕", 11, "bold")
        self._draw(bg_color)
        self.bind("<Enter>", lambda e: self._draw(hover_color))
        self.bind("<Leave>", lambda e: self._draw(bg_color))
        self.bind("<Button-1>", lambda e: self._on_click())

    def _draw(self, color):
        self.delete("all")
        r = self.radius
        w, h = self.width, self.height
        # 둥근 사각형
        self.create_arc(0, 0, 2*r, 2*r, start=90, extent=90, fill=color, outline=color)
        self.create_arc(w-2*r, 0, w, 2*r, start=0, extent=90, fill=color, outline=color)
        self.create_arc(0, h-2*r, 2*r, h, start=180, extent=90, fill=color, outline=color)
        self.create_arc(w-2*r, h-2*r, w, h, start=270, extent=90, fill=color, outline=color)
        self.create_rectangle(r, 0, w-r, h, fill=color, outline=color)
        self.create_rectangle(0, r, w, h-r, fill=color, outline=color)
        self.create_text(w//2, h//2, text=self.text, fill=self.fg_color,
                         font=self.font_spec)

    def _on_click(self):
        self._draw(self.hover_color)
        self.after(100, lambda: self._draw(self.bg_color))
        if self.command:
            self.command()


# ─── 둥근 Frame 대용 (Canvas로 카드 그리기) ─────────────────────────────────
def draw_rounded_frame(canvas, x1, y1, x2, y2, radius=16, fill="#FFFFFF", outline=BORDER_COLOR):
    r = radius
    canvas.create_arc(x1, y1, x1+2*r, y1+2*r, start=90, extent=90, fill=fill, outline=outline)
    canvas.create_arc(x2-2*r, y1, x2, y1+2*r, start=0, extent=90, fill=fill, outline=outline)
    canvas.create_arc(x1, y2-2*r, x1+2*r, y2, start=180, extent=90, fill=fill, outline=outline)
    canvas.create_arc(x2-2*r, y2-2*r, x2, y2, start=270, extent=90, fill=fill, outline=outline)
    canvas.create_rectangle(x1+r, y1, x2-r, y2, fill=fill, outline=fill)
    canvas.create_rectangle(x1, y1+r, x2, y2-r, fill=fill, outline=fill)
    # 테두리 라인
    canvas.create_line(x1+r, y1, x2-r, y1, fill=outline)
    canvas.create_line(x1+r, y2, x2-r, y2, fill=outline)
    canvas.create_line(x1, y1+r, x1, y2-r, fill=outline)
    canvas.create_line(x2, y1+r, x2, y2-r, fill=outline)


# ─── 비즈니스 로직 ──────────────────────────────────────────────────────────
def generate_answer():
    user_input = text_input.get("1.0", tk.END).strip()
    if not user_input:
        messagebox.showwarning("입력 확인", "민원 내용을 입력하거나 파일을 불러와주세요.")
        return

    try:
        data_path = resource_path("minwon_data.xlsx")
        if not os.path.exists(data_path):
            messagebox.showerror("오류", f"'{data_path}' 파일을 찾을 수 없습니다.")
            return

        df = pd.read_excel(data_path)

        found_answer = False
        for _, row in df.iterrows():
            keywords = str(row.iloc[1]).split(',')
            for keyword in keywords:
                if keyword.strip() and keyword.strip() in user_input:
                    category   = row.iloc[0]
                    department = row.iloc[2]
                    contact    = row.iloc[3]
                    body       = row.iloc[4]

                    final_answer = f"""[협조답변] 안녕하십니까?
귀하께서 응답소(국민신문고)를 통해 신청하신 민원에 대한 검토 결과를 다음과 같이 알려드립니다.

먼저 {category} 관련으로 불편을 겪게 되신 점에 대해 깊은 위로의 말씀을 드립니다.

귀하의 민원내용은 '{category} 문의'에 대한 사항으로 이해하였습니다.
이에 대한 질의사항을 신중히 검토한 의견은 다음과 같습니다.

[검토 내용]
{body}

위 답변 내용과 관련하여 추가적인 설명이 필요하신 경우, 서울특별시 {department} (☎ {contact})로 연락주시면 친절히 안내해 드리겠습니다.

귀하의 가정에 늘 건강과 행복이 가득하시길 기원합니다. 감사합니다."""

                    text_output.config(state=tk.NORMAL)
                    text_output.delete("1.0", tk.END)
                    text_output.insert(tk.END, final_answer)
                    text_output.config(state=tk.DISABLED)
                    found_answer = True
                    break
            if found_answer:
                break

        if not found_answer:
            messagebox.showinfo("검색 결과", "일치하는 답변 템플릿을 찾지 못했습니다.\n입력 내용을 확인해 주세요.")

    except Exception as e:
        messagebox.showerror("오류", f"데이터를 처리하는 중 오류가 발생했습니다: {e}")


def upload_file():
    filepath = filedialog.askopenfilename(filetypes=[("텍스트 파일", "*.txt")])
    if not filepath:
        return
    try:
        with open(filepath, "r", encoding="utf-8") as f:
            content = f.read()
            text_input.delete("1.0", tk.END)
            text_input.insert(tk.END, content)
    except Exception as e:
        messagebox.showerror("오류", f"파일을 읽는 중 오류가 발생했습니다: {e}")


def copy_output():
    content = text_output.get("1.0", tk.END).strip()
    if content:
        window.clipboard_clear()
        window.clipboard_append(content)
        messagebox.showinfo("복사 완료", "답변 초안이 클립보드에 복사되었습니다.")
    else:
        messagebox.showwarning("내용 없음", "복사할 답변 초안이 없습니다.")


# ─── GUI 초기화 ──────────────────────────────────────────────────────────────
import tkinter.font as tkfont

window = tk.Tk()
window.title("서울시 민원 답변 초안 생성기")
window.geometry("860x860")
window.resizable(True, True)
window.configure(bg=BG_COLOR)

# 폰트
TITLE_FONT    = get_font(20, "bold")
SUBTITLE_FONT = get_font(12, "bold")
NORMAL_FONT   = get_font(11)
SMALL_FONT    = get_font(9)

# ─── 헤더 ────────────────────────────────────────────────────────────────────
header_frame = tk.Frame(window, bg=HEADER_BG, pady=0)
header_frame.pack(fill="x")

# 헤더 내부 top padding용 Frame
tk.Frame(header_frame, bg=HEADER_BG, height=18).pack()

# 로고
try:
    logo_path = resource_path("seoul_logo.png")
    from PIL import Image, ImageTk
    img = Image.open(logo_path)
    img.thumbnail((72, 72), Image.LANCZOS)
    logo_img = ImageTk.PhotoImage(img)
    logo_label = tk.Label(header_frame, image=logo_img, bg=HEADER_BG)
    logo_label.image = logo_img
    logo_label.pack(side="left", padx=(30, 10))
except Exception:
    try:
        logo_path = resource_path("seoul_logo.png")
        raw = tk.PhotoImage(file=logo_path)
        factor = max(1, raw.width() // 72)
        logo_img = raw.subsample(factor, factor)
        logo_label = tk.Label(header_frame, image=logo_img, bg=HEADER_BG)
        logo_label.image = logo_img
        logo_label.pack(side="left", padx=(30, 10))
    except Exception:
        tk.Label(header_frame, text="🏙️", font=("맑은 고딕", 28), bg=HEADER_BG, fg=PRIMARY_COLOR
                 ).pack(side="left", padx=(30, 10))

title_block = tk.Frame(header_frame, bg=HEADER_BG)
title_block.pack(side="left", pady=(0, 0))

tk.Label(title_block, text="민원 답변 초안 생성기",
         font=TITLE_FONT, fg=TEXT_COLOR, bg=HEADER_BG).pack(anchor="w")
tk.Label(title_block, text="서울특별시 공무원을 위한 스마트 민원 도우미",
         font=SMALL_FONT, fg=TEXT_MUTED, bg=HEADER_BG).pack(anchor="w")

tk.Frame(header_frame, bg=HEADER_BG, height=18).pack()

# 헤더 하단 구분선
tk.Frame(window, bg=BORDER_COLOR, height=1).pack(fill="x")

# ─── 메인 스크롤 영역 ────────────────────────────────────────────────────────
main_canvas = tk.Canvas(window, bg=BG_COLOR, highlightthickness=0)
scrollbar = tk.Scrollbar(window, orient="vertical", command=main_canvas.yview)
main_canvas.configure(yscrollcommand=scrollbar.set)
scrollbar.pack(side="right", fill="y")
main_canvas.pack(side="left", fill="both", expand=True)

scroll_frame = tk.Frame(main_canvas, bg=BG_COLOR)
scroll_window = main_canvas.create_window((0, 0), window=scroll_frame, anchor="nw")

def on_frame_configure(event):
    main_canvas.configure(scrollregion=main_canvas.bbox("all"))
scroll_frame.bind("<Configure>", on_frame_configure)

def on_canvas_configure(event):
    main_canvas.itemconfig(scroll_window, width=event.width)
main_canvas.bind("<Configure>", on_canvas_configure)

def _on_mousewheel(event):
    main_canvas.yview_scroll(int(-1*(event.delta/120)), "units")
main_canvas.bind_all("<MouseWheel>", _on_mousewheel)

# ─── 컨텐츠 컨테이너 ─────────────────────────────────────────────────────────
pad_x = 36
container = tk.Frame(scroll_frame, bg=BG_COLOR)
container.pack(fill="both", expand=True, padx=pad_x, pady=24)

# ── 섹션 라벨 헬퍼 ──────────────────────────────────────────────────────────
def section_label(parent, text, color=TEXT_COLOR):
    tk.Label(parent, text=text, font=SUBTITLE_FONT,
             fg=color, bg=BG_COLOR, anchor="w").pack(anchor="w", pady=(0, 8))

# ── 카드 헬퍼 (흰 배경 + 둥근 테두리 효과 – Frame + highlight) ──────────────
def make_card(parent, bg=CARD_COLOR):
    card = tk.Frame(parent, bg=bg,
                    highlightthickness=1,
                    highlightbackground=BORDER_COLOR,
                    highlightcolor=PRIMARY_COLOR,
                    relief="flat")
    # 모서리 둥글기는 tk.Frame 자체는 미지원이나 highlight+flat 조합으로 시각적 유사효과
    return card

# ─── 1. 민원 입력 섹션 ───────────────────────────────────────────────────────
section_label(container, "  📝  민원 내용 입력", TEXT_COLOR)

input_card = make_card(container, INPUT_BG)
input_card.pack(fill="x", ipady=4)

text_input = tk.Text(
    input_card, height=9,
    font=NORMAL_FONT,
    undo=True, relief="flat",
    bg=INPUT_BG, fg=TEXT_COLOR,
    insertbackground=PRIMARY_COLOR,
    selectbackground="#C5D8FF",
    padx=12, pady=10,
    wrap="word"
)
text_input.pack(fill="x", padx=2, pady=2)

# placeholder 효과
PLACEHOLDER = "여기에 민원 내용을 붙여넣으세요..."

def on_focus_in(event):
    if text_input.get("1.0", tk.END).strip() == PLACEHOLDER:
        text_input.delete("1.0", tk.END)
        text_input.config(fg=TEXT_COLOR)

def on_focus_out(event):
    if not text_input.get("1.0", tk.END).strip():
        text_input.insert("1.0", PLACEHOLDER)
        text_input.config(fg=TEXT_MUTED)

text_input.insert("1.0", PLACEHOLDER)
text_input.config(fg=TEXT_MUTED)
text_input.bind("<FocusIn>", on_focus_in)
text_input.bind("<FocusOut>", on_focus_out)

# ─── 버튼 행 ─────────────────────────────────────────────────────────────────
btn_row = tk.Frame(container, bg=BG_COLOR)
btn_row.pack(fill="x", pady=(12, 4))

upload_btn = RoundedButton(
    btn_row, text="📂  파일 불러오기",
    command=upload_file,
    width=170, height=38, radius=18,
    bg_color=SECONDARY_COLOR, fg_color=PRIMARY_COLOR,
    hover_color="#D8E8FF",
    font_spec=(FONT_FAMILY, 10, "bold")
)
upload_btn.pack(side="right")

# 구분선
tk.Frame(container, bg=BORDER_COLOR, height=1).pack(fill="x", pady=(8, 16))

# ─── 핵심 액션 버튼 ──────────────────────────────────────────────────────────
generate_btn = RoundedButton(
    container, text="✨  답변 초안 생성하기",
    command=generate_answer,
    width=300, height=50, radius=24,
    bg_color=PRIMARY_COLOR, fg_color="#FFFFFF",
    hover_color=PRIMARY_HOVER,
    font_spec=(FONT_FAMILY, 13, "bold")
)
generate_btn.pack(pady=(0, 20))

# ─── 2. 답변 출력 섹션 ───────────────────────────────────────────────────────
section_label(container, "  ✅  서울시 민원 답변 초안", ACCENT_GREEN)

output_card = make_card(container, "#F7FFF9")
output_card.pack(fill="both", expand=True)

text_output = tk.Text(
    output_card, height=16,
    font=NORMAL_FONT,
    relief="flat",
    bg="#F7FFF9", fg=TEXT_COLOR,
    selectbackground="#C5D8FF",
    state=tk.DISABLED,
    padx=12, pady=10,
    wrap="word"
)
text_output.pack(fill="both", expand=True, padx=2, pady=2)

# 복사 버튼
copy_btn = RoundedButton(
    container, text="📋  답변 복사하기",
    command=copy_output,
    width=160, height=36, radius=17,
    bg_color=ACCENT_GREEN, fg_color="#FFFFFF",
    hover_color="#58B078",
    font_spec=(FONT_FAMILY, 10, "bold")
)
copy_btn.pack(anchor="e", pady=(10, 0))

# ─── 푸터 ────────────────────────────────────────────────────────────────────
tk.Frame(window, bg=BORDER_COLOR, height=1).pack(fill="x", side="bottom")
tk.Label(window,
         text="© Seoul Metropolitan Government  |  민원 답변 초안 생성기 v2.1",
         font=SMALL_FONT, fg=TEXT_MUTED, bg=BG_COLOR, pady=8
         ).pack(side="bottom")

window.mainloop()
