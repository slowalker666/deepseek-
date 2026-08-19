import os
import json
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
from pathlib import Path
from openai import OpenAI
from PIL import Image, ImageTk
import sys
import uuid
from datetime import datetime
import docx
from docx.oxml.ns import qn
from tkinterdnd2 import DND_FILES, TkinterDnD
import threading

# ==================== 配置部分 ====================
CONFIG_FILE = "config.json"

DEEPSEEK_BLUE = "#3C5DFF"
DEEPSEEK_BLUE_DARK = "#1E3A5F"
DEEPSEEK_BLUE_LIGHT = "#E8EDFF"

USER_BUBBLE_BG = "#E8F4FD"
USER_BUBBLE_FG = "#1E293B"
AI_BUBBLE_BG = "#FFFFFF"
AI_BUBBLE_FG = "#1E293B"

LIGHT_THEME = {
    "name": "light",
    "bg": "#F5F7FA",
    "fg": "#1E293B",
    "secondary_bg": "#FFFFFF",
    "input_bg": "#FFFFFF",
    "border": "#E2E8F0",
    "accent": DEEPSEEK_BLUE,
    "accent_light": DEEPSEEK_BLUE_LIGHT,
    "user_msg_bg": USER_BUBBLE_BG,
    "user_msg_fg": USER_BUBBLE_FG,
    "ai_msg_bg": AI_BUBBLE_BG,
    "ai_msg_fg": AI_BUBBLE_FG,
    "system_msg": "#F59E0B",
    "tree_bg": "#FFFFFF",
    "tree_fg": "#1E293B",
    "tree_selected": DEEPSEEK_BLUE_LIGHT,
    "button_bg": DEEPSEEK_BLUE,
    "button_fg": "#FFFFFF"
}

DARK_THEME = {
    "name": "dark",
    "bg": "#0F172A",
    "fg": "#E2E8F0",
    "secondary_bg": "#1E293B",
    "input_bg": "#1E293B",
    "border": "#334155",
    "accent": DEEPSEEK_BLUE,
    "accent_light": "#1E3A5F",
    "user_msg_bg": "#1E3A5F",
    "user_msg_fg": "#E2E8F0",
    "ai_msg_bg": "#1E293B",
    "ai_msg_fg": "#E2E8F0",
    "system_msg": "#FBBF24",
    "tree_bg": "#1E293B",
    "tree_fg": "#E2E8F0",
    "tree_selected": "#1E3A5F",
    "button_bg": DEEPSEEK_BLUE,
    "button_fg": "#FFFFFF"
}


def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def save_config(config):
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


def get_api_key():
    env_file = ".env"
    if os.path.exists(env_file):
        with open(env_file, 'r', encoding='utf-8') as f:
            for line in f:
                if line.startswith("DEEPSEEK_API_KEY="):
                    return line.strip().split("=", 1)[1]
    config = load_config()
    return config.get("api_key", "")


def set_api_key(api_key):
    config = load_config()
    config["api_key"] = api_key
    save_config(config)


def get_base_path():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(__file__)


# ==================== 圆角按钮类 ====================
class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, bg_color, fg_color, width=70, height=32, **kwargs):
        self.bg_color = bg_color
        self.fg_color = fg_color
        self.command = command
        self.text = text
        self.width = width
        self.height = height
        try:
            parent_bg = parent.cget("bg")
        except:
            parent_bg = "#F5F7FA"
        super().__init__(parent, width=width, height=height, highlightthickness=0, bg=parent_bg)
        self.bind("<Button-1>", self._on_click)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.draw_button()

    def draw_button(self):
        self.delete("all")
        w = self.width
        h = self.height
        r = 12
        self.create_rounded_rect(0, 0, w, h, r, fill=self.bg_color, outline="")
        self.create_text(w // 2, h // 2, text=self.text, fill=self.fg_color, font=("微软雅黑", 9, "bold"))

    def set_text(self, text):
        self.text = text
        self.draw_button()

    def create_rounded_rect(self, x1, y1, x2, y2, r, **kwargs):
        points = []
        points.append((x1 + r, y1))
        points.append((x2 - r, y1))
        points.append((x2, y1))
        points.append((x2, y1 + r))
        points.append((x2, y2 - r))
        points.append((x2, y2))
        points.append((x2 - r, y2))
        points.append((x1 + r, y2))
        points.append((x1, y2))
        points.append((x1, y2 - r))
        points.append((x1, y1 + r))
        points.append((x1, y1))
        flat_points = []
        for p in points:
            flat_points.extend(p)
        return self.create_polygon(flat_points, smooth=True, **kwargs)

    def _on_click(self, event):
        if self.command:
            self.command()

    def _on_enter(self, event):
        self.configure(cursor="hand2")

    def _on_leave(self, event):
        self.configure(cursor="")


# ==================== AI 文档编译器 ====================
class AIDocumentCompiler:
    PROMPTS = {
        "📝 格式化文档": "请帮我格式化以下文档，保持原意不变，修正语法错误，优化段落结构。\n\n文档内容：\n{content}\n\n请直接输出格式化后的文档，不要添加任何解释。",
        "📊 总结文档": "请帮我总结以下文档，提取核心要点，使用简洁的语言。\n\n文档内容：\n{content}\n\n请直接输出总结内容。",
        "🌐 翻译成英文": "请将以下文档翻译成英文：\n{content}\n\n请直接输出英文翻译。",
        "🌏 翻译成中文": "请将以下文档翻译成中文：\n{content}\n\n请直接输出中文翻译。",
        "✏️ 润色文档": "请帮我润色以下文档，提升语言表达，使逻辑更清晰。\n\n文档内容：\n{content}\n\n请直接输出润色后的文档。",
        "🔑 提取关键词": "请从以下文档中提取5-10个最重要的关键词，按重要性排序，输出为逗号分隔的列表。\n\n文档内容：\n{content}\n\n请直接输出关键词列表。",
        "❓ 生成问答": "请根据以下文档生成3个问题和对应的答案。\n\n文档内容：\n{content}\n\n请按格式输出：\nQ1: [问题]\nA1: [答案]\nQ2: [问题]\nA2: [答案]\nQ3: [问题]\nA3: [答案]",
        "📑 生成大纲": "请为以下文档生成大纲，层级清晰。\n\n文档内容：\n{content}\n\n请直接输出大纲。"
    }

    @classmethod
    def get_actions(cls):
        return list(cls.PROMPTS.keys())

    @classmethod
    def get_prompt(cls, action, content):
        template = cls.PROMPTS.get(action, list(cls.PROMPTS.values())[0])
        return template.format(content=content)


# ==================== 文档生成器 ====================
class DocumentGenerator:
    DOC_START = "<<<<<<DOC_START>>>>>>"
    DOC_END = "<<<<<<DOC_END>>>>>>"

    @classmethod
    def get_document_prompt(cls, user_requirement, doc_type, context):
        type_name = "文本文件" if doc_type == ".txt" else "Word文档"
        prompt = f"""你是一个专业的文档生成助手。

【输出格式要求 - 必须严格遵守】
1. 文档内容必须放在以下两个标记之间：
   {cls.DOC_START}
   这里是文档内容
   {cls.DOC_END}

2. 标记前后不要有任何额外文字
3. 标记必须成对出现，且只出现一对
4. 文档内容直接输出，不需要"以下是文档"之类的说明

【用户要求】
{user_requirement}

【对话上下文】
{context}

【示例输出】
{cls.DOC_START}
这是根据要求生成的文档内容...
{cls.DOC_END}

请严格按照格式输出："""
        return prompt

    @classmethod
    def extract_document(cls, ai_response):
        if cls.DOC_START in ai_response and cls.DOC_END in ai_response:
            start_idx = ai_response.find(cls.DOC_START) + len(cls.DOC_START)
            end_idx = ai_response.find(cls.DOC_END)
            return ai_response[start_idx:end_idx].strip()
        return None


# ==================== 标签页文档编辑器 ====================
class DocumentEditor:
    def __init__(self, parent, theme, root):
        self.parent = parent
        self.theme = theme
        self.root = root
        self.notebook = ttk.Notebook(parent)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        self.tabs = {}
        self.next_tab_id = 1
        self.new_tab()

    def new_tab(self, filepath=None, content=None):
        tab_id = self.next_tab_id
        self.next_tab_id += 1
        tab_frame = ttk.Frame(self.notebook)
        self.notebook.add(tab_frame, text="新建文档")
        toolbar = ttk.Frame(tab_frame)
        toolbar.pack(fill=tk.X, padx=5, pady=5)
        ttk.Button(toolbar, text="💾 保存", command=lambda: self.save_tab(tab_id)).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="📂 打开", command=lambda: self.open_in_tab(tab_id)).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="❌ 关闭", command=lambda: self.close_tab(tab_id)).pack(side=tk.LEFT, padx=2)
        compile_btn = ttk.Button(toolbar, text="🤖 AI 编译", command=lambda: self.show_compile_menu(tab_id))
        compile_btn.pack(side=tk.LEFT, padx=2)
        # 在 toolbar 中，compile_btn 后面添加
        status_label = ttk.Label(toolbar, text="未保存", foreground="gray")
        status_label.pack(side=tk.LEFT, padx=10)
        text_widget = tk.Text(tab_frame, wrap=tk.WORD, font=("Consolas", 11),
                              bg=self.theme["input_bg"], fg=self.theme["fg"],
                              insertbackground=self.theme["fg"])
        text_widget.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        scrollbar = ttk.Scrollbar(text_widget, orient="vertical", command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.bind("<<Modified>>", lambda e: self.on_modified(tab_id))
        text_widget.bind("<Button-3>", self.show_context_menu)
        self.tabs[tab_id] = {
            "path": filepath,
            "text_widget": text_widget,
            "status_label": status_label,
            "modified": False,
            "tab_frame": tab_frame,
            "compile_btn": compile_btn,
            "compile_menu": None
        }
        if filepath:
            self.load_file_to_tab(tab_id, filepath)
        if content:
            text_widget.insert(1.0, content)
            self.on_modified(tab_id)
        self.notebook.select(tab_frame)
        return tab_id

    def show_context_menu(self, event):
        text_widget = event.widget
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="📄 生成文档", command=lambda: self.trigger_document_generation(text_widget))
        menu.add_separator()
        menu.add_command(label="✂️ 剪切", command=lambda: text_widget.event_generate("<<Cut>>"))
        menu.add_command(label="📋 复制", command=lambda: text_widget.event_generate("<<Copy>>"))
        menu.add_command(label="📌 粘贴", command=lambda: text_widget.event_generate("<<Paste>>"))
        menu.post(event.x_root, event.y_root)

    def trigger_document_generation(self, text_widget):
        if self.on_generate_callback:
            cursor_pos = text_widget.index(tk.INSERT)
            self.on_generate_callback(cursor_pos)

    def set_generate_callback(self, callback):
        self.on_generate_callback = callback

    def show_compile_menu(self, tab_id):
        tab = self.tabs.get(tab_id)
        if not tab:
            return
        if tab.get("compile_menu"):
            tab["compile_menu"].destroy()
        menu = tk.Menu(self.parent, tearoff=0)
        for action in AIDocumentCompiler.get_actions():
            menu.add_command(label=action, command=lambda a=action: self.compile_document(tab_id, a))
        btn = tab.get("compile_btn")
        if btn:
            x = btn.winfo_rootx()
            y = btn.winfo_rooty() + btn.winfo_height()
            menu.post(x, y)
        else:
            menu.post(self.parent.winfo_pointerx(), self.parent.winfo_pointery())
        tab["compile_menu"] = menu

    def compile_document(self, tab_id, action):
        tab = self.tabs.get(tab_id)
        if not tab:
            return
        content = tab["text_widget"].get(1.0, tk.END).rstrip()
        if not content:
            messagebox.showwarning("警告", "没有可编译的内容")
            return
        if self.on_compile_callback:
            self.on_compile_callback(action, content, tab_id)

    def set_compile_callback(self, callback):
        self.on_compile_callback = callback

    def update_compile_result(self, tab_id, result):
        new_tab_id = self.new_tab(content=result)
        self.tabs[new_tab_id]["modified"] = True
        self.tabs[new_tab_id]["status_label"].config(text="✏️ 编译结果（未保存）", foreground="orange")
        self.notebook.tab(self.tabs[new_tab_id]["tab_frame"], text="AI 编译结果")
        messagebox.showinfo("AI 编译完成", "编译结果已在新标签页中打开，点击「保存」选择位置和格式。")

    def load_file_to_tab(self, tab_id, filepath):
        ext = os.path.splitext(filepath)[1].lower()
        try:
            if ext == '.docx':
                doc = docx.Document(filepath)
                content = '\n'.join([para.text for para in doc.paragraphs])
            else:
                with open(filepath, 'r', encoding='utf-8') as f:
                    content = f.read()
            text_widget = self.tabs[tab_id]["text_widget"]
            text_widget.delete(1.0, tk.END)
            text_widget.insert(1.0, content)
            self.tabs[tab_id]["path"] = filepath
            self.tabs[tab_id]["modified"] = False
            self.tabs[tab_id]["status_label"].config(text=os.path.basename(filepath), foreground="green")
            self.notebook.tab(self.tabs[tab_id]["tab_frame"], text=os.path.basename(filepath))
        except Exception as e:
            messagebox.showerror("错误", f"打开文件失败：{e}")

    def save_tab(self, tab_id):
        tab = self.tabs.get(tab_id)
        if not tab:
            return
        filepath = tab["path"]
        if not filepath:
            filepath = filedialog.asksaveasfilename(
                defaultextension=".txt",
                filetypes=[("文本文件", "*.txt"), ("Word文档", "*.docx")]
            )
            if not filepath:
                return
            tab["path"] = filepath
        content = tab["text_widget"].get(1.0, tk.END).rstrip()
        ext = os.path.splitext(filepath)[1].lower()
        try:
            if ext == '.docx':
                doc = docx.Document()
                style = doc.styles['Normal']
                style.font.name = '宋体'
                style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                for line in content.split('\n'):
                    p = doc.add_paragraph(line)
                    p.style.font.name = '宋体'
                    p.style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                doc.save(filepath)
            else:
                with open(filepath, 'w', encoding='utf-8') as f:
                    f.write(content)
            tab["modified"] = False
            tab["status_label"].config(text=os.path.basename(filepath), foreground="green")
            self.notebook.tab(tab["tab_frame"], text=os.path.basename(filepath))
            messagebox.showinfo("成功", "文件已保存")
        except Exception as e:
            messagebox.showerror("错误", f"保存失败：{e}")

    def open_in_tab(self, tab_id):
        filepath = filedialog.askopenfilename(
            filetypes=[("文档文件", "*.txt *.docx"), ("文本文件", "*.txt"), ("Word文档", "*.docx")]
        )
        if filepath:
            self.load_file_to_tab(tab_id, filepath)

    def close_tab(self, tab_id):
        tab = self.tabs.get(tab_id)
        if tab and tab["modified"]:
            if not messagebox.askyesno("确认", "文件未保存，是否关闭？"):
                return
        self.notebook.forget(tab["tab_frame"])
        del self.tabs[tab_id]
        if not self.tabs:
            self.new_tab()

    def on_modified(self, tab_id):
        tab = self.tabs.get(tab_id)
        if tab:
            tab["modified"] = True
            tab["status_label"].config(text="✏️ 已修改", foreground="orange")
            tab["text_widget"].edit_modified(False)

    def update_theme(self, theme):
        self.theme = theme
        for tab_id, tab in self.tabs.items():
            tab["text_widget"].configure(bg=theme["input_bg"], fg=theme["fg"], insertbackground=theme["fg"])

    def write_to_current_tab(self, content, cursor_pos=None):
        current_index = self.notebook.index(self.notebook.select())
        for tab_id, tab in self.tabs.items():
            if self.notebook.index(tab["tab_frame"]) == current_index:
                text_widget = tab["text_widget"]
                text_widget.configure(state=tk.NORMAL)
                if cursor_pos:
                    text_widget.mark_set(tk.INSERT, cursor_pos)
                else:
                    cursor_pos = text_widget.index(tk.INSERT)
                for char in content:
                    text_widget.insert(tk.INSERT, char)
                    text_widget.see(tk.INSERT)
                    text_widget.update_idletasks()
                    self.root.update_idletasks()
                text_widget.insert(tk.INSERT, "\n\n")
                self.on_modified(tab_id)
                text_widget.see(tk.INSERT)
                return True
        print(f"未找到当前标签页，current_index={current_index}")
        return False

    def get_current_document_type(self):
        current_tab = self.notebook.select()
        for tab_id, tab in self.tabs.items():
            if tab["tab_frame"] == current_tab:
                filepath = tab.get("path")
                if filepath:
                    ext = os.path.splitext(filepath)[1].lower()
                    return ext if ext in ['.txt', '.docx'] else '.txt'
                return '.txt'
        return '.txt'

    def get_current_text_widget(self):
        current_tab = self.notebook.select()
        for tab_id, tab in self.tabs.items():
            if tab["tab_frame"] == current_tab:
                return tab["text_widget"]
        return None


# ==================== 主应用类 ====================
class DeepSeekNote:
    def __init__(self, root):
        self.root = root
        self.root.title("DeepSeek Note")
        self.set_window_icon()

        width = 450  # 宽度
        height = 650  # 高度（更竖长）
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        root.geometry(f"{width}x{height}+{x}+{y}")
        root.minsize(450,550)

        self.conversations = {}
        self.current_conv_id = None
        self.client = None
        self.cloud_client = None
        self.local_client = None
        self.is_in_welcome_mode = True
        self.pending_files = []
        self.is_generating = False
        self.current_stream_response = None
        self.model_type = "cloud"
        self.local_model_name = "deepseek-r1:7b"
        self.ollama_base_url = "http://localhost:11434/v1"
        self.current_model = "deepseek-chat"

        self.sidebar_collapsed = False

        config = load_config()
        self.current_theme = config.get("theme", "light")
        self.theme = DARK_THEME if self.current_theme == "dark" else LIGHT_THEME
        self.current_mode = "通用助手"
        self.root_dir = str(Path.home() / "Documents" / "DeepSeekNote")
        os.makedirs(self.root_dir, exist_ok=True)

        self.load_conversations()
        self.icons = {}
        self.load_icons()
        self.welcome_logo_img = None
        self.load_logo()
        self.init_api_client()
        self.setup_ui()
        self.apply_theme()
        self.refresh_file_tree()

        self.root.bind("<Control-s>", lambda e: self.doc_editor.save_tab(self.get_current_tab_id()))
        self.root.bind("<Control-n>", lambda e: self.show_new_note_menu())
        self.root.bind("<Control-w>", lambda e: self.close_current_tab())
        self.root.bind("<F5>", lambda e: self.refresh_file_tree())

        self.root.drop_target_register(DND_FILES)
        self.root.dnd_bind('<<Drop>>', self.on_drop)

        root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.show_welcome_screen()
        if not get_api_key():
            self.add_chat_message("系统", "⚠️ 请先点击「🔑 设置 API Key」配置你的 DeepSeek API Key")

    # ==================== 模型相关方法 ====================
    def init_api_client(self):
        import urllib.request
        api_key = get_api_key()
        if api_key:
            try:
                self.cloud_client = OpenAI(api_key=api_key, base_url="https://api.deepseek.com")
            except:
                self.cloud_client = None
        else:
            self.cloud_client = None

        try:
            self.local_client = OpenAI(api_key="ollama", base_url=self.ollama_base_url)
            req = urllib.request.Request("http://localhost:11434/api/tags", method="GET")
            with urllib.request.urlopen(req, timeout=5) as response:
                if response.status != 200:
                    self.local_client = None
        except:
            self.local_client = None

        return self.switch_model_client()

    def switch_model_client(self):
        if self.model_type == "cloud":
            if self.cloud_client:
                self.client = self.cloud_client
                self.current_model = "deepseek-chat"
                return True
            else:
                messagebox.showerror("错误", "云端 API 未配置，请先设置 API Key")
                return False
        else:
            if self.local_client:
                self.client = self.local_client
                self.current_model = self.local_model_name
                return True
            else:
                messagebox.showerror("错误", "本地 Ollama 未连接，请确保 Ollama 正在运行")
                return False


    def open_local_model_settings(self):
        import urllib.request
        settings_window = tk.Toplevel(self.root)
        settings_window.title("本地模型设置")
        settings_window.geometry("500x400")
        settings_window.transient(self.root)
        settings_window.grab_set()

        main_frame = ttk.Frame(settings_window, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ollama_frame = ttk.LabelFrame(main_frame, text="Ollama 设置", padding=10)
        ollama_frame.pack(fill=tk.X, pady=(0, 15))

        ttk.Label(ollama_frame, text="服务地址:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.ollama_url_entry = ttk.Entry(ollama_frame, width=40)
        self.ollama_url_entry.insert(0, self.ollama_base_url)
        self.ollama_url_entry.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(ollama_frame, text="模型名称:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        self.ollama_model_entry = ttk.Entry(ollama_frame, width=40)
        self.ollama_model_entry.insert(0, self.local_model_name)
        self.ollama_model_entry.grid(row=1, column=1, padx=5, pady=5)

        def test_connection():
            url = self.ollama_url_entry.get().replace("/v1", "")
            try:
                req = urllib.request.Request(f"{url}/api/tags", method="GET")
                with urllib.request.urlopen(req, timeout=5) as response:
                    if response.status == 200:
                        self.ollama_status_label.config(text="状态: ✅ 连接成功", foreground="green")
                    else:
                        self.ollama_status_label.config(text="状态: ❌ 连接失败", foreground="red")
            except:
                self.ollama_status_label.config(text="状态: ❌ 连接失败", foreground="red")

        test_btn = ttk.Button(ollama_frame, text="测试连接", command=test_connection)
        test_btn.grid(row=2, column=0, columnspan=2, pady=10)

        self.ollama_status_label = ttk.Label(ollama_frame, text="状态: 未测试", foreground="gray")
        self.ollama_status_label.grid(row=3, column=0, columnspan=2, pady=5)

        def save_settings():
            new_url = self.ollama_url_entry.get().strip()
            new_model = self.ollama_model_entry.get().strip()
            if new_url:
                self.ollama_base_url = new_url
            if new_model:
                self.local_model_name = new_model
            try:
                self.local_client = OpenAI(api_key="ollama", base_url=self.ollama_base_url)
                messagebox.showinfo("成功", "本地模型设置已保存！")
            except:
                messagebox.showwarning("警告", "设置已保存，但连接失败")
            self.on_model_change()

        save_btn = ttk.Button(main_frame, text="保存设置", command=save_settings)
        save_btn.pack(pady=10)

        info_label = ttk.Label(main_frame, text="提示：需要先安装 Ollama 并运行 `ollama serve`", foreground="gray")
        info_label.pack()

    # ==================== 原有方法 ====================
    def get_current_tab_id(self):
        current_tab = self.doc_editor.notebook.select()
        for tab_id, tab in self.doc_editor.tabs.items():
            if tab["tab_frame"] == current_tab:
                return tab_id
        return None

    def close_current_tab(self):
        tab_id = self.get_current_tab_id()
        if tab_id:
            self.doc_editor.close_tab(tab_id)

    def show_new_note_menu(self):
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="📄 文本文件 (.txt)", command=lambda: self.create_new_note_with_ext(".txt"))
        menu.add_command(label="📃 Word文档 (.docx)", command=lambda: self.create_new_note_with_ext(".docx"))
        if hasattr(self, 'new_note_btn'):
            x = self.new_note_btn.winfo_rootx()
            y = self.new_note_btn.winfo_rooty() + self.new_note_btn.winfo_height()
            menu.post(x, y)
        else:
            menu.post(self.root.winfo_pointerx(), self.root.winfo_pointery())

    def create_new_note_with_ext(self, ext):
        type_name = "文本文件" if ext == ".txt" else "Word文档"
        existing_files = [f for f in os.listdir(self.root_dir) if f.startswith("新建笔记") and f.endswith(ext)]
        numbers = []
        for f in existing_files:
            try:
                num = int(f.replace("新建笔记", "").replace(ext, ""))
                numbers.append(num)
            except:
                pass
        next_num = max(numbers) + 1 if numbers else 1
        filename = f"新建笔记{next_num}{ext}"
        filepath = os.path.join(self.root_dir, filename)
        try:
            if ext == ".txt":
                with open(filepath, 'w', encoding='utf-8') as f:
                    f.write("")
            else:
                doc = docx.Document()
                doc.save(filepath)
            self.refresh_file_tree()
            self.doc_editor.new_tab(filepath=filepath)
            self.add_chat_message("系统", f"已创建{type_name}：{filename}")
        except Exception as e:
            messagebox.showerror("错误", f"创建文件失败：{e}")

    def on_generate_document(self, cursor_pos):
        if self.is_generating:
            messagebox.showwarning("警告", "正在生成文档，请稍后")
            return
        user_requirement = simpledialog.askstring(
            "生成文档",
            "请输入文档要求：\n（AI 将根据对话上下文生成文档，并自动写入当前位置）",
            parent=self.root
        )
        if user_requirement:
            self.generate_document_from_context(user_requirement, cursor_pos)

    def generate_document_from_context(self, user_requirement, cursor_pos):
        if self.is_generating:
            return
        self.is_generating = True

        # 获取当前对话的模型类型
        conv = self.conversations.get(self.current_conv_id, {})
        model_type = conv.get("model_type", "cloud")

        if model_type == "cloud":
            client = self.cloud_client
            model_name = "deepseek-chat"
            if not client:
                messagebox.showerror("错误", "云端 API 未配置，请先设置 API Key")
                self.is_generating = False
                return
        else:
            client = self.local_client
            model_name = self.local_model_name
            if not client:
                messagebox.showerror("错误", "本地 Ollama 未连接，请确保 Ollama 正在运行")
                self.is_generating = False
                return

        doc_type = self.doc_editor.get_current_document_type()
        conv_data = self.conversations.get(self.current_conv_id, {})
        messages = conv_data.get("messages", [])

        context = ""
        for msg in messages[-10:]:
            role = "用户" if msg["role"] == "user" else "AI"
            content = msg["content"][:500]
            context += f"\n{role}：{content}\n"

        prompt = DocumentGenerator.get_document_prompt(user_requirement, doc_type, context)
        self.add_chat_message("系统", f"正在根据要求生成{doc_type}文档...")

        def stream_document():
            try:
                response = client.chat.completions.create(
                    model=model_name,
                    messages=[
                        {"role": "system",
                         "content": "你是一个专业的文档生成助手。严格按照输出格式要求，使用 DOC_START 和 DOC_END 标记文档内容。"},
                        {"role": "user", "content": prompt}
                    ],
                    stream=True
                )
                full_response = ""
                self.root.after(0, lambda: self.chat_display.configure(state=tk.NORMAL))
                for chunk in response:
                    if chunk.choices[0].delta.content:
                        content = chunk.choices[0].delta.content
                        full_response += content
                        self.root.after(0, lambda c=content: self.append_to_chat(c))
                self.root.after(0, lambda: self.chat_display.configure(state=tk.DISABLED))
                self.root.after(0, lambda: self.finish_document_generation(full_response, cursor_pos))
            except Exception as e:
                self.root.after(0, lambda: self.add_chat_message("系统", f"文档生成失败：{e}"))
                self.root.after(0, lambda: messagebox.showerror("错误", f"文档生成失败：{e}"))
                self.root.after(0, lambda: setattr(self, 'is_generating', False))

        threading.Thread(target=stream_document, daemon=True).start()

        def stream_document():
            try:
                response = self.client.chat.completions.create(
                    model=self.current_model,
                    messages=[
                        {"role": "system", "content": "你是一个专业的文档生成助手。严格按照输出格式要求，使用 DOC_START 和 DOC_END 标记文档内容。"},
                        {"role": "user", "content": prompt}
                    ],
                    stream=True
                )
                full_response = ""
                self.root.after(0, lambda: self.chat_display.configure(state=tk.NORMAL))
                for chunk in response:
                    if chunk.choices[0].delta.content:
                        content = chunk.choices[0].delta.content
                        full_response += content
                        self.root.after(0, lambda c=content: self.append_to_chat(c))
                self.root.after(0, lambda: self.chat_display.configure(state=tk.DISABLED))
                self.root.after(0, lambda: self.finish_document_generation(full_response, cursor_pos))
            except Exception as e:
                self.root.after(0, lambda: self.add_chat_message("系统", f"文档生成失败：{e}"))
                self.root.after(0, lambda: messagebox.showerror("错误", f"文档生成失败：{e}"))
                self.root.after(0, lambda: setattr(self, 'is_generating', False))

        threading.Thread(target=stream_document, daemon=True).start()

    def append_to_chat(self, content):
        try:
            self.chat_display.configure(state=tk.NORMAL)
            self.chat_display.insert(tk.END, content)
            self.chat_display.see(tk.END)
            self.chat_display.configure(state=tk.DISABLED)
        except:
            pass

    def finish_document_generation(self, full_response, cursor_pos):
        if self.current_conv_id:
            conv = self.conversations.get(self.current_conv_id)
            if conv:
                conv["messages"].append({"role": "assistant", "content": full_response})
                self.save_conversations()
        document_content = DocumentGenerator.extract_document(full_response)
        if document_content:
            success = self.doc_editor.write_to_current_tab(document_content, cursor_pos)
            if success:
                self.add_chat_message("系统", "✅ 文档已写入编辑器")
            else:
                self.add_chat_message("系统", "❌ 写入失败：未找到当前编辑器标签页")
        else:
            if messagebox.askyesno("提取失败", "未能自动识别文档内容，是否将完整回复写入编辑器？"):
                success = self.doc_editor.write_to_current_tab(full_response, cursor_pos)
                if success:
                    self.add_chat_message("系统", "✅ 文档已写入编辑器")
                else:
                    self.add_chat_message("系统", "❌ 写入失败：未找到当前编辑器标签页")
        self.is_generating = False

    def set_window_icon(self):
        try:
            icon_path = os.path.join(get_base_path(), "deepseek_icon.ico")
            if os.path.exists(icon_path):
                self.root.iconbitmap(icon_path)
        except:
            pass

    def load_icons(self):
        icon_names = ["folder", "file", "python", "markdown", "json"]
        icons_path = os.path.join(get_base_path(), "icons")
        if not os.path.exists(icons_path):
            os.makedirs(icons_path, exist_ok=True)
        for name in icon_names:
            icon_path = os.path.join(icons_path, f"{name}.png")
            if os.path.exists(icon_path):
                try:
                    img = Image.open(icon_path)
                    img = img.resize((16, 16), Image.Resampling.LANCZOS)
                    self.icons[name] = ImageTk.PhotoImage(img)
                except:
                    pass

    def get_icon(self, name, default_emoji):
        if name in self.icons:
            return self.icons[name]
        return None

    def load_logo(self):
        try:
            logo_path = os.path.join(get_base_path(), "deepseek_logo.png")
            if os.path.exists(logo_path):
                img = Image.open(logo_path)
                original_width, original_height = img.size
                target_width = 300
                target_height = int(original_height * (target_width / original_width))
                img = img.resize((target_width, target_height), Image.Resampling.LANCZOS)
                self.welcome_logo_img = ImageTk.PhotoImage(img)
        except:
            pass

    def read_file_content(self, filepath):
        ext = os.path.splitext(filepath)[1].lower()
        try:
            if ext == '.docx':
                doc = docx.Document(filepath)
                return '\n'.join([para.text for para in doc.paragraphs])
            else:
                with open(filepath, 'r', encoding='utf-8') as f:
                    return f.read()
        except:
            return f"读取文件失败：{filepath}"

    def on_drop(self, event):
        files = self.root.tk.splitlist(event.data)
        for f in files:
            if os.path.isfile(f):
                self.pending_files.append(f)
                self.add_pending_files_display()

    def add_pending_files_display(self):
        if hasattr(self, 'pending_label') and self.pending_label:
            self.pending_label.destroy()
        if self.pending_files:
            pending_frame = tk.Frame(self.user_input.master, bg=self.theme["accent_light"])
            pending_frame.pack(fill=tk.X, padx=5, pady=(0, 5))
            self.pending_label = pending_frame
            files_text = "📎 待发送：" + ", ".join([os.path.basename(f) for f in self.pending_files])
            label = tk.Label(pending_frame, text=files_text, bg=self.theme["accent_light"], fg=self.theme["accent"],
                             font=("微软雅黑", 9))
            label.pack(side=tk.LEFT, padx=5)
            clear_btn = tk.Button(pending_frame, text="✖", command=self.clear_pending_files,
                                  bg=self.theme["accent_light"], fg=self.theme["accent"], relief="flat",
                                  font=("微软雅黑", 9))
            clear_btn.pack(side=tk.RIGHT, padx=5)

    def clear_pending_files(self):
        self.pending_files = []
        if hasattr(self, 'pending_label') and self.pending_label:
            self.pending_label.destroy()
            self.pending_label = None

    def load_conversations(self):
        conv_file = os.path.join(get_base_path(), "conversations.json")
        if os.path.exists(conv_file):
            try:
                with open(conv_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    self.conversations = data.get("conversations", {})
                    self.current_conv_id = data.get("current_id")
                    for cid, conv in self.conversations.items():
                        if "internal_id" not in conv:
                            conv["internal_id"] = cid
                        if "is_renamed" not in conv:
                            conv["is_renamed"] = False
                        if "model_type" not in conv:
                            conv["model_type"] = "cloud"
                        if "model_name" not in conv:
                            conv["model_name"] = "deepseek-chat"
            except:
                self.conversations = {}
                self.current_conv_id = None

        if not self.conversations:
            new_id = str(uuid.uuid4())[:8]
            self.conversations[new_id] = {
                "internal_id": new_id,
                "name": "新对话",
                "messages": [],
                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                "pinned": False,
                "is_renamed": False,
                "model_type": "cloud",
                "model_name": "deepseek-chat"
            }
            self.current_conv_id = new_id

    def save_conversations(self):
        conv_file = os.path.join(get_base_path(), "conversations.json")
        with open(conv_file, 'w', encoding='utf-8') as f:
            json.dump({"conversations": self.conversations, "current_id": self.current_conv_id}, f, ensure_ascii=False, indent=2)

    def apply_theme(self):
        style = ttk.Style()
        style.configure("TFrame", background=self.theme["bg"])
        style.configure("TLabel", background=self.theme["bg"], foreground=self.theme["fg"])
        style.configure("TLabelframe", background=self.theme["bg"], foreground=self.theme["fg"])
        style.configure("TLabelframe.Label", background=self.theme["bg"], foreground=self.theme["fg"])
        self.root.configure(bg=self.theme["bg"])

        if hasattr(self, 'conv_display'):
            self.conv_display.configure(bg=self.theme["tree_bg"], fg=self.theme["tree_fg"])

        if hasattr(self, 'file_tree'):
            style.configure("Treeview", background=self.theme["tree_bg"], foreground=self.theme["tree_fg"],
                            fieldbackground=self.theme["tree_bg"])
            style.map("Treeview", background=[("selected", self.theme["tree_selected"])])

        if hasattr(self, 'chat_display'):
            self.chat_display.configure(bg=self.theme["bg"], fg=self.theme["fg"])
            self.chat_display.tag_config("user_msg", background=self.theme["user_msg_bg"],
                                         foreground=self.theme["user_msg_fg"], font=("微软雅黑", 10),
                                         wrap=tk.WORD, justify="right")
            self.chat_display.tag_config("ai_msg", background=self.theme["ai_msg_bg"],
                                         foreground=self.theme["ai_msg_fg"], font=("微软雅黑", 10),
                                         wrap=tk.WORD, justify="left")

        if hasattr(self, 'user_input'):
            self.user_input.configure(bg=self.theme["input_bg"], fg=self.theme["fg"], insertbackground=self.theme["fg"])

        if hasattr(self, 'mode_frame'):
            self.mode_frame.configure(bg=self.theme["accent_light"])
            for child in self.mode_frame.winfo_children():
                if isinstance(child, tk.Label):
                    child.configure(bg=self.theme["accent_light"], fg=self.theme["accent"])
                elif isinstance(child, tk.Radiobutton):
                    child.configure(bg=self.theme["accent_light"], fg=self.theme["fg"],
                                    selectcolor=self.theme["accent_light"], activebackground=self.theme["accent_light"])

        if hasattr(self, 'input_bg_id') and self.input_bg_id:
            self.input_canvas.itemconfig(self.input_bg_id, fill=self.theme["input_bg"])

        if hasattr(self, 'send_btn'):
            self.send_btn.bg_color = self.theme["button_bg"]
            self.send_btn.fg_color = self.theme["button_fg"]
            self.send_btn.draw_button()

        if hasattr(self, 'doc_editor'):
            self.doc_editor.update_theme(self.theme)

    def setup_ui(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="新建笔记", command=self.show_new_note_menu, accelerator="Ctrl+N")
        file_menu.add_command(label="打开", command=self.open_file_dialog)
        file_menu.add_command(label="保存", command=lambda: self.doc_editor.save_tab(self.get_current_tab_id()), accelerator="Ctrl+S")
        file_menu.add_separator()
        file_menu.add_command(label="切换笔记目录", command=self.change_root_dir)
        file_menu.add_separator()
        file_menu.add_command(label="关闭标签页", command=self.close_current_tab, accelerator="Ctrl+W")
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self.on_closing)
        view_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="视图", menu=view_menu)
        view_menu.add_command(label="🌞 日间模式", command=lambda: self.set_theme("light"))
        view_menu.add_command(label="🌙 夜间模式", command=lambda: self.set_theme("dark"))
        settings_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="设置", menu=settings_menu)
        settings_menu.add_command(label="设置 API Key", command=self.setup_api_key)
        settings_menu.add_separator()
        settings_menu.add_command(label="本地模型设置", command=self.open_local_model_settings)
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="帮助", menu=help_menu)
        help_menu.add_command(label="关于", command=self.show_about)

        self.main_pane = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        self.main_pane.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 左侧边栏
        self.left_frame = ttk.Frame(self.main_pane)
        self.main_pane.add(self.left_frame, weight=0)

        # 折叠按钮
        self.collapse_btn = ttk.Button(self.left_frame, text="◀", width=3, command=self.toggle_sidebar)
        self.collapse_btn.pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        self.left_content = ttk.Frame(self.left_frame)
        self.left_content.pack(fill=tk.BOTH, expand=True)

        left_pane = ttk.PanedWindow(self.left_content, orient=tk.VERTICAL)
        left_pane.pack(fill=tk.BOTH, expand=True)

        # 对话历史
        conv_frame = ttk.LabelFrame(left_pane, text="💬 对话历史", padding=5)
        left_pane.add(conv_frame, weight=1)
        conv_toolbar = ttk.Frame(conv_frame)
        conv_toolbar.pack(fill=tk.X, pady=(0, 5))
        self.new_conv_btn = ttk.Button(conv_toolbar, text="➕ 新对话", command=self.show_new_conv_menu)
        self.new_conv_btn.pack(side=tk.LEFT, padx=2)
        ttk.Button(conv_toolbar, text="🔄 刷新", command=self.refresh_ui).pack(side=tk.LEFT, padx=2)
        conv_list_frame = ttk.Frame(conv_frame)
        conv_list_frame.pack(fill=tk.BOTH, expand=True)

        # 使用 Text 组件替代 Listbox
        self.conv_display = tk.Text(conv_list_frame, wrap=tk.NONE, font=("微软雅黑", 10),
                                    relief="flat", borderwidth=0, padx=5, pady=5,
                                    cursor="hand2", bg=self.theme["tree_bg"], fg=self.theme["tree_fg"],
                                    spacing1=2, spacing2=2, spacing3=2)  # 添加这行
        conv_scrollbar = ttk.Scrollbar(conv_list_frame, orient="vertical", command=self.conv_display.yview)
        self.conv_display.configure(yscrollcommand=conv_scrollbar.set, state=tk.DISABLED)

        self.conv_display.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        conv_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定点击事件
        self.conv_display.bind("<Button-1>", self.on_conv_click)

        # 存储位置映射
        self.conv_positions = {}

        self.conv_context_menu = tk.Menu(self.root, tearoff=0)
        self.conv_context_menu.add_command(label="✏️ 重命名", command=self.rename_conversation)
        self.conv_context_menu.add_command(label="📌 置顶", command=self.pin_conversation)
        self.conv_context_menu.add_command(label="📌 取消置顶", command=self.unpin_conversation)
        self.conv_context_menu.add_separator()
        self.conv_context_menu.add_command(label="🗑️ 删除", command=self.delete_conversation)
        self.conv_display.bind("<Button-3>", self.show_conv_context_menu)

        # 文件边栏
        file_frame = ttk.LabelFrame(left_pane, text="📁 文件边栏", padding=5)
        left_pane.add(file_frame, weight=2)
        file_toolbar = ttk.Frame(file_frame)
        file_toolbar.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(file_toolbar, text="📂 切换目录", command=self.change_root_dir).pack(side=tk.LEFT, padx=2)
        ttk.Button(file_toolbar, text="🔄 刷新", command=self.refresh_file_tree).pack(side=tk.LEFT, padx=2)
        self.new_note_btn = ttk.Button(file_toolbar, text="📄 新建笔记", command=self.show_new_note_menu)
        self.new_note_btn.pack(side=tk.LEFT, padx=2)
        tree_frame = ttk.Frame(file_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        self.file_tree = ttk.Treeview(tree_frame, show="tree", selectmode="browse")
        tree_scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=tree_scrollbar.set)
        self.file_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_tree.bind("<Double-1>", self.on_file_double_click)

        self.file_context_menu = tk.Menu(self.root, tearoff=0)
        self.file_context_menu.add_command(label="✏️ 重命名", command=self.rename_file)
        self.file_context_menu.add_command(label="🗑️ 删除", command=self.delete_file)
        self.file_context_menu.add_separator()
        self.file_context_menu.add_command(label="🔄 刷新", command=self.refresh_file_tree)
        self.file_tree.bind("<Button-3>", self.show_file_context_menu)

        # 中间编辑器 - 用 Frame 包装，方便 pack 控制
        self.center_container = ttk.Frame(self.main_pane)
        self.main_pane.add(self.center_container, weight=0)

        self.center_frame = ttk.Frame(self.center_container)
        self.center_frame.pack(fill=tk.BOTH, expand=True)
        self.doc_editor = DocumentEditor(self.center_frame, self.theme, self.root)
        self.doc_editor.set_compile_callback(self.on_ai_compile)
        self.doc_editor.set_generate_callback(self.on_generate_document)

        # 右侧聊天栏
        self.right_frame = ttk.LabelFrame(self.main_pane, text="🐋 DeepSeek AI", padding=5)
        self.main_pane.add(self.right_frame, weight=8)

        # 聊天栏顶部工具栏
        chat_top_bar = ttk.Frame(self.right_frame)
        chat_top_bar.pack(fill=tk.X, pady=(0, 5))
        # ☰ 按钮（折叠左侧边栏）
        self.sidebar_toggle_btn = ttk.Button(chat_top_bar, text="☰", width=3, command=self.toggle_sidebar)
        self.sidebar_toggle_btn.pack(side=tk.LEFT, padx=2)

        # 收起编辑器按钮
        self.collapse_editor_btn = ttk.Button(chat_top_bar, text="📝", width=3, command=self.toggle_editor_panel)
        self.collapse_editor_btn.pack(side=tk.LEFT, padx=2)

        # 模式选择
        self.mode_frame = tk.Frame(self.right_frame, height=40, relief="flat")
        self.mode_frame.pack(fill=tk.X, pady=(0, 10))
        self.mode_frame.pack_propagate(False)
        tk.Label(self.mode_frame, text="🎯 模式：", font=("微软雅黑", 10)).pack(side=tk.LEFT, padx=5)
        self.mode_var = tk.StringVar(value="通用助手")
        modes = ["通用助手", "代码专家", "写作助手", "翻译助手", "学习导师"]
        for mode in modes:
            rb = tk.Radiobutton(self.mode_frame, text=mode, variable=self.mode_var, value=mode,
                                command=self.change_mode, relief="flat")
            rb.pack(side=tk.LEFT, padx=5)

        chat_frame = ttk.Frame(self.right_frame)
        chat_frame.pack(fill=tk.BOTH, expand=True)
        self.chat_canvas = tk.Canvas(chat_frame, highlightthickness=0, bg=self.theme["bg"])
        self.chat_canvas.pack(fill=tk.BOTH, expand=True)
        self.chat_display = tk.Text(self.chat_canvas, wrap=tk.WORD, font=("微软雅黑", 10), relief="flat", borderwidth=0,
                                    padx=10, pady=10)
        chat_scrollbar = ttk.Scrollbar(self.chat_canvas, orient="vertical", command=self.chat_display.yview)
        self.chat_display.configure(yscrollcommand=chat_scrollbar.set, state=tk.DISABLED)
        self.text_window_id = self.chat_canvas.create_window(0, 0, window=self.chat_display, anchor="nw", width=400)
        self.scrollbar_window_id = self.chat_canvas.create_window(0, 0, window=chat_scrollbar, anchor="ne")
        self.chat_canvas.bind("<Configure>", self.on_canvas_configure)

        input_frame = ttk.Frame(self.right_frame)
        input_frame.pack(fill=tk.X, pady=(5, 0))
        self.input_canvas = tk.Canvas(input_frame, highlightthickness=0, bg=self.theme["bg"], height=80)
        self.input_canvas.pack(fill=tk.X, padx=5, pady=5)
        self.user_input = tk.Text(self.input_canvas, wrap=tk.WORD, height=3, font=("微软雅黑", 10), relief="flat",
                                  borderwidth=0, highlightthickness=0)
        self.input_window_id = self.input_canvas.create_window(5, 5, window=self.user_input, anchor="nw", width=400)
        self.input_canvas.bind("<Configure>", self.on_input_canvas_configure)

        button_frame = ttk.Frame(input_frame)
        button_frame.pack(fill=tk.X, pady=(0, 5))
        self.send_btn = RoundedButton(button_frame, text="发送", command=self.send_message,
                                      bg_color=self.theme["button_bg"], fg_color=self.theme["button_fg"], width=60, height=32)
        self.send_btn.pack(side=tk.LEFT, padx=5)
        self.ref_btn = RoundedButton(button_frame, text="📎 引用文件", command=self.select_file_for_ref,
                                     bg_color=self.theme["secondary_bg"], fg_color=self.theme["fg"], width=80, height=32)
        self.ref_btn.pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="🗑️ 清空对话", command=self.clear_current_chat).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="🔑 设置 Key", command=self.setup_api_key).pack(side=tk.LEFT, padx=2)
        hint_label = ttk.Label(button_frame, text="Ctrl+Enter 发送 | 拖拽文件到此处 | 编辑器右键生成文档", foreground="gray")
        hint_label.pack(side=tk.RIGHT, padx=5)
        self.user_input.bind("<Control-Return>", lambda e: self.send_message())

        # 在 setup_ui 最后，self.toggle_sidebar() 之前添加：
        self.sidebar_collapsed = True
        self.editor_panel_collapsed = True
        self._reorder_panes()  # 初始只添加聊天框
        self.collapse_btn.config(text="▶")
        self.collapse_editor_btn.config(text="📁")
        self.sidebar_toggle_btn.config(text="☰")

        # 初始化折叠状态
        self.sidebar_collapsed = True
        self.editor_panel_collapsed = True
        self._reorder_panes()
        self.collapse_btn.config(text="▶")
        self.collapse_editor_btn.config(text="📁")
        self.sidebar_toggle_btn.config(text="☰")
        self.refresh_conversation_list()

    def _reorder_panes(self):
        """重新按正确顺序添加所有面板（边栏 → 编辑器 → 聊天框）并设置权重"""
        # 先移除所有面板
        for pane in self.main_pane.panes():
            self.main_pane.forget(pane)

        # 按正确顺序添加，并设置权重
        # 边栏（如果未折叠）
        if not self.sidebar_collapsed:
            self.main_pane.add(self.left_frame, weight=2)

        # 编辑器（如果未折叠）
        if not self.editor_panel_collapsed:
            self.main_pane.add(self.center_container, weight=5)

        # 聊天框（始终存在）
        self.main_pane.add(self.right_frame, weight=8)
    def toggle_sidebar(self):
        """切换左侧边栏显示/隐藏"""
        if not hasattr(self, 'sidebar_collapsed'):
            self.sidebar_collapsed = False

        if self.sidebar_collapsed:
            # 展开边栏
            current_width = self.root.winfo_width()
            self.root.geometry(f"{current_width + 200}x{self.root.winfo_height()}")
            self.sidebar_collapsed = False
        else:
            # 隐藏边栏
            current_width = self.root.winfo_width()
            self.root.geometry(f"{current_width - 200}x{self.root.winfo_height()}")
            self.sidebar_collapsed = True

        # 重新排列面板
        self._reorder_panes()

        self.collapse_btn.config(text="◀" if not self.sidebar_collapsed else "▶")
        self.sidebar_toggle_btn.config(text="☰")


    def on_ai_compile(self, action, content, tab_id):
        # 获取当前对话的模型类型
        conv = self.conversations.get(self.current_conv_id, {})
        model_type = conv.get("model_type", "cloud")

        if model_type == "cloud":
            client = self.cloud_client
            model_name = "deepseek-chat"
        else:
            client = self.local_client
            model_name = self.local_model_name

        if not client:
            messagebox.showerror("错误", f"{'云端' if model_type == 'cloud' else '本地'}模型未配置")
            return

        prompt = AIDocumentCompiler.get_prompt(action, content)
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[{"role": "user", "content": prompt}],
                stream=True
            )
            full_response = ""
            for chunk in response:
                if chunk.choices[0].delta.content:
                    full_response += chunk.choices[0].delta.content
            self.doc_editor.update_compile_result(tab_id, full_response)
        except Exception as e:
            messagebox.showerror("错误", f"AI 编译失败：{e}")

    def refresh_ui(self):
        self.apply_theme()
        self.refresh_conversation_list()
        self.refresh_file_tree()

    def select_file_for_ref(self):
        filepath = filedialog.askopenfilename(
            title="选择要引用的文件",
            filetypes=[("文本文件", "*.txt"), ("Markdown", "*.md"), ("Word文档", "*.docx"), ("Python", "*.py"), ("所有文件", "*.*")]
        )
        if filepath:
            self.pending_files.append(filepath)
            self.add_pending_files_display()

    def on_input_canvas_configure(self, event):
        w = event.width
        h = event.height
        if hasattr(self, 'input_bg_id') and self.input_bg_id:
            self.input_canvas.delete(self.input_bg_id)
        r = 12
        points = [(r, 0), (w - r, 0), (w, 0), (w, r), (w, h - r), (w, h), (w - r, h), (r, h), (0, h), (0, h - r), (0, r), (0, 0)]
        flat_points = []
        for p in points:
            flat_points.extend(p)
        self.input_bg_id = self.input_canvas.create_polygon(flat_points, smooth=True, fill=self.theme["input_bg"], outline="")
        self.input_canvas.itemconfig(self.input_window_id, width=w - 10)
        self.input_canvas.coords(self.input_window_id, 5, 5)
        self.user_input.configure(height=3)

    def toggle_editor_panel(self):
        """折叠/展开编辑器面板"""
        if not hasattr(self, 'editor_panel_collapsed'):
            self.editor_panel_collapsed = False

        if self.editor_panel_collapsed:
            # 展开编辑器
            current_width = self.root.winfo_width()
            self.root.geometry(f"{current_width + 300}x{self.root.winfo_height()}")
            self.editor_panel_collapsed = False
        else:
            # 折叠编辑器
            current_width = self.root.winfo_width()
            self.root.geometry(f"{current_width - 300}x{self.root.winfo_height()}")
            self.editor_panel_collapsed = True

        # 重新排列面板
        self._reorder_panes()

        self.collapse_editor_btn.config(text="📝" if not self.editor_panel_collapsed else "📁")
    def on_canvas_configure(self, event):
        self.chat_canvas.itemconfig(self.text_window_id, width=event.width - 25)
        self.chat_canvas.coords(self.scrollbar_window_id, event.width - 20, 0)

    def refresh_conversation_list(self):
        """刷新对话列表（使用 Text 组件，支持不同颜色）"""
        self.conv_display.configure(state=tk.NORMAL)
        self.conv_display.delete(1.0, tk.END)

        pinned = []
        normal = []
        for conv_id, conv in self.conversations.items():
            if conv.get("pinned", False):
                pinned.append((conv_id, conv))
            else:
                normal.append((conv_id, conv))

        self.conv_positions = {}
        self.conv_id_list = []

        # 插入置顶对话
        for conv_id, conv in pinned:
            name = conv.get("name", "未命名")
            model_type = conv.get("model_type", "cloud")
            self._insert_conv_line(conv_id, name, model_type, pinned=True)

        # 插入普通对话
        for conv_id, conv in normal:
            name = conv.get("name", "未命名")
            model_type = conv.get("model_type", "cloud")
            self._insert_conv_line(conv_id, name, model_type, pinned=False)

        # 高亮当前选中的对话
        if self.current_conv_id and self.current_conv_id in self.conv_positions:
            start, end = self.conv_positions[self.current_conv_id]
            self.conv_display.tag_add("selected", start, end)
            self.conv_display.tag_config("selected", background="#3C5DFF", foreground="white")
            # 滚动到选中行
            self.conv_display.see(start)

        self.conv_display.configure(state=tk.DISABLED)

    def _insert_conv_line(self, conv_id, name, model_type, pinned=False):
        """插入一行对话"""
        # 前缀（置顶图标）
        prefix = "📌 " if pinned else "   "

        # 状态标签文字
        status_text = "云端" if model_type == "cloud" else "本地"

        # 实心大圆点
        dot = "⬤"

        # 构建整行文本：左边名字，右边状态标签+圆点
        line = f"{prefix}{name}\t{status_text} {dot}\n"

        # 插入文本
        start_pos = self.conv_display.index(tk.END)
        self.conv_display.insert(tk.END, line)
        end_pos = self.conv_display.index(tk.END)

        # 保存位置信息
        self.conv_positions[conv_id] = (start_pos, end_pos)
        self.conv_id_list.append(conv_id)

        if model_type == "cloud":
            # 云端：整行蓝色
            self.conv_display.tag_add(f"cloud_{conv_id}", start_pos, end_pos)
            self.conv_display.tag_config(f"cloud_{conv_id}", foreground="#3C5DFF")  # 蓝色
        else:
            # 本地：对话名黑色，状态标签和圆点绿色
            # 计算状态标签的位置（name 之后）
            name_end = f"{start_pos}+{len(prefix) + len(name)}c"
            status_start = f"{name_end}+1c"  # 跳过制表符
            dot_end = f"{end_pos}-1c"

            self.conv_display.tag_add(f"local_status_{conv_id}", status_start, dot_end)
            self.conv_display.tag_config(f"local_status_{conv_id}", foreground="#10B981")  # 绿色

    def show_conv_context_menu(self, event):
        # 获取点击位置的行
        index = self.conv_display.index(f"@{event.x},{event.y}")
        # 查找对应的对话 ID
        for conv_id, (start, end) in self.conv_positions.items():
            if self.conv_display.compare(index, ">=", start) and self.conv_display.compare(index, "<", end):
                self.context_conv_id = conv_id
                conv = self.conversations[self.context_conv_id]
                is_pinned = conv.get("pinned", False)
                self.conv_context_menu.entryconfig("📌 置顶", state="normal" if not is_pinned else "disabled")
                self.conv_context_menu.entryconfig("📌 取消置顶", state="normal" if is_pinned else "disabled")
                self.conv_context_menu.post(event.x_root, event.y_root)
                break

    def rename_conversation(self):
        conv = self.conversations.get(self.context_conv_id)
        if not conv:
            return
        new_name = simpledialog.askstring("重命名对话", "请输入新名称：", initialvalue=conv.get("name", ""), parent=self.root)
        if new_name and new_name.strip():
            conv["name"] = new_name.strip()
            conv["is_renamed"] = True
            self.save_conversations()
            self.refresh_conversation_list()

    def pin_conversation(self):
        conv = self.conversations.get(self.context_conv_id)
        if conv:
            conv["pinned"] = True
            self.save_conversations()
            self.refresh_conversation_list()

    def unpin_conversation(self):
        conv = self.conversations.get(self.context_conv_id)
        if conv:
            conv["pinned"] = False
            self.save_conversations()
            self.refresh_conversation_list()

    def new_conversation(self):
        self.create_new_conversation_with_model(self.model_type)

    def show_new_conv_menu(self):
        menu = tk.Menu(self.root, tearoff=0)
        if self.cloud_client:
            menu.add_command(label="🌐 云端 DeepSeek", command=lambda: self.create_new_conversation_with_model("cloud"))
        else:
            menu.add_command(label="🌐 云端 DeepSeek (未配置)", state="disabled")
        menu.add_separator()
        if self.local_client:
            menu.add_command(label="🖥️ 本地 Ollama", command=lambda: self.create_new_conversation_with_model("local"))
        else:
            menu.add_command(label="🖥️ 本地 Ollama (未连接)", state="disabled")
        x = self.new_conv_btn.winfo_rootx()
        y = self.new_conv_btn.winfo_rooty() + self.new_conv_btn.winfo_height()
        menu.post(x, y)

    def create_new_conversation_with_model(self, model_type):
        new_id = str(uuid.uuid4())[:8]
        self.conversations[new_id] = {
            "internal_id": new_id,
            "name": f"对话 {len(self.conversations) + 1}",
            "messages": [],
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "pinned": False,
            "is_renamed": False,
            "model_type": model_type,
            "model_name": "deepseek-chat" if model_type == "cloud" else self.local_model_name
        }
        self.current_conv_id = new_id
        self.is_in_welcome_mode = True
        self.refresh_conversation_list()
        self.save_conversations()
        self.chat_display.configure(state=tk.NORMAL)
        self.chat_display.delete(1.0, tk.END)
        self.chat_display.configure(state=tk.DISABLED)
        self.show_welcome_screen()

    def delete_conversation(self):
        if len(self.conversations) <= 1:
            messagebox.showwarning("警告", "至少保留一个对话")
            return
        if messagebox.askyesno("确认", "删除当前对话？"):
            del self.conversations[self.context_conv_id]
            self.current_conv_id = list(self.conversations.keys())[0]
            self.refresh_conversation_list()
            self.save_conversations()
            self.load_conversation_to_display()

    def on_conv_click(self, event):
        """点击对话列表"""
        # 获取点击位置的行号
        index = self.conv_display.index(f"@{event.x},{event.y}")
        # 提取行号（如 "1.0" 中的 "1"）
        line_num = int(float(index))

        # 遍历查找该行对应的对话
        for conv_id, (start, end) in self.conv_positions.items():
            start_line = int(float(start))
            end_line = int(float(end))
            if start_line <= line_num < end_line:
                if conv_id == self.current_conv_id and not self.is_in_welcome_mode:
                    self.current_conv_id = None
                    self.is_in_welcome_mode = True
                    self.show_welcome_screen()
                    self.refresh_conversation_list()
                else:
                    self.current_conv_id = conv_id
                    self.is_in_welcome_mode = False
                    self.save_conversations()
                    self.load_conversation_to_display()
                break

    def load_conversation_to_display(self):
        conv = self.conversations.get(self.current_conv_id, {})
        messages = conv.get("messages", [])
        self.chat_display.configure(state=tk.NORMAL)
        self.chat_display.delete(1.0, tk.END)
        if not messages:
            self.show_welcome_screen()
        else:
            self.is_in_welcome_mode = False
            if hasattr(self, 'welcome_frame') and self.welcome_frame.winfo_exists():
                self.welcome_frame.destroy()
            for msg in messages:
                role = msg.get("role", "")
                content = msg.get("content", "")
                if role == "user":
                    self._insert_message("用户", content)
                elif role == "assistant":
                    self._insert_message("AI", content)
        self.chat_display.configure(state=tk.DISABLED)

    def _insert_message(self, sender, message):
        if sender == "用户":
            self.chat_display.insert(tk.END, "\n", "spacer")
            self.chat_display.insert(tk.END, f"{message}\n", "user_msg")
        else:
            self.chat_display.insert(tk.END, f"{message}\n", "ai_msg")
        self.chat_display.insert(tk.END, "\n", "spacer")
        self.chat_display.tag_config("user_msg", background=self.theme["user_msg_bg"],
                                     foreground=self.theme["user_msg_fg"], font=("微软雅黑", 10),
                                     wrap=tk.WORD, justify="right")
        self.chat_display.tag_config("ai_msg", background=self.theme["ai_msg_bg"],
                                     foreground=self.theme["ai_msg_fg"], font=("微软雅黑", 10),
                                     wrap=tk.WORD, justify="left")
        self.chat_display.see(tk.END)

    def show_welcome_screen(self):
        self.chat_display.configure(state=tk.NORMAL)
        self.chat_display.delete(1.0, tk.END)
        self.chat_display.configure(state=tk.DISABLED)
        self.is_in_welcome_mode = True
        if hasattr(self, 'welcome_frame') and self.welcome_frame.winfo_exists():
            self.welcome_frame.destroy()
        self.welcome_frame = tk.Frame(self.chat_canvas, bg=self.theme["bg"])
        self.welcome_frame_window = self.chat_canvas.create_window(self.chat_canvas.winfo_width() // 2,
                                                                   self.chat_canvas.winfo_height() // 2,
                                                                   window=self.welcome_frame, anchor="center")
        if self.welcome_logo_img:
            logo_label = tk.Label(self.welcome_frame, image=self.welcome_logo_img, bg=self.theme["bg"])
            logo_label.pack(pady=(20, 10))
        else:
            logo_label = tk.Label(self.welcome_frame, text="🐋", font=("微软雅黑", 48), bg=self.theme["bg"],
                                  fg=self.theme["accent"])
            logo_label.pack(pady=(20, 10))
        welcome_text = f"""
你好！我是你的 AI 助手

我可以在以下方面帮助你：
• 💬 回答问题与对话
• 📝 润色文章与写作
• 💻 编写代码与调试
• 🌐 多语言翻译
• 📚 学习辅导与解惑
• 🤖 AI 文档编译（编辑器中点击「AI 编译」）
• 📄 右键编辑器选择「生成文档」可直接写入

{'─' * 40}

💬 左侧：对话历史管理（右键重命名/置顶）
📁 文件边栏：右键重命名/删除笔记
📝 中间：标签页编辑器（支持 .txt 和 .docx）
🎯 上方：选择不同的工作模式
📄 Ctrl+N：新建文档（选择格式）
📎 拖拽文件到输入框可预读
"""
        text_label = tk.Label(self.welcome_frame, text=welcome_text, font=("微软雅黑", 10), justify="center",
                              bg=self.theme["bg"], fg=self.theme["fg"])
        text_label.pack()
        self.chat_canvas.bind("<Configure>", self.on_welcome_configure)

    def on_welcome_configure(self, event):
        if hasattr(self, 'welcome_frame_window'):
            self.chat_canvas.coords(self.welcome_frame_window, event.width // 2, event.height // 2)

    def add_chat_message(self, sender, message, save=True):
        self.chat_display.configure(state=tk.NORMAL)
        if self.is_in_welcome_mode:
            self.is_in_welcome_mode = False
        if hasattr(self, 'welcome_frame') and self.welcome_frame.winfo_exists():
            self.welcome_frame.destroy()
        if sender == "用户":
            self.chat_display.insert(tk.END, "\n", "spacer")
            self.chat_display.insert(tk.END, f"{message}\n", "user_msg")
        elif sender == "AI":
            self.chat_display.insert(tk.END, f"{message}\n", "ai_msg")
        else:
            self.chat_display.insert(tk.END, f"💬 {sender}：{message}\n", "system_msg")
        self.chat_display.insert(tk.END, "\n", "spacer")
        self.chat_display.tag_config("user_msg", background=self.theme["user_msg_bg"],
                                     foreground=self.theme["user_msg_fg"], font=("微软雅黑", 10),
                                     wrap=tk.WORD, justify="right")
        self.chat_display.tag_config("ai_msg", background=self.theme["ai_msg_bg"],
                                     foreground=self.theme["ai_msg_fg"], font=("微软雅黑", 10),
                                     wrap=tk.WORD, justify="left")
        self.chat_display.tag_config("system_msg", foreground=self.theme["system_msg"], font=("微软雅黑", 9))
        self.chat_display.see(tk.END)
        self.chat_display.configure(state=tk.DISABLED)
        if save and sender in ["用户", "AI"] and self.current_conv_id:
            conv = self.conversations.get(self.current_conv_id)
            if conv:
                role = "user" if sender == "用户" else "assistant"
                conv["messages"].append({"role": role, "content": message})
                if len(conv["messages"]) == 1 and sender == "用户" and not conv.get("is_renamed", False):
                    conv["name"] = message[:20] + ("..." if len(message) > 20 else "")
                    self.refresh_conversation_list()
                self.save_conversations()

    def clear_current_chat(self):
        if self.current_conv_id:
            conv = self.conversations.get(self.current_conv_id)
            if conv:
                conv["messages"] = []
                self.save_conversations()
        self.chat_display.configure(state=tk.NORMAL)
        self.chat_display.delete(1.0, tk.END)
        self.chat_display.configure(state=tk.DISABLED)
        self.show_welcome_screen()

    def send_message(self):
        if self.is_generating:
            self.stop_generation()
            return

        # 如果没有当前对话，先创建
        if not self.current_conv_id:
            choice = messagebox.askyesno(
                "新建对话",
                "选择对话类型：\n\n点击「是」创建云端对话\n点击「否」创建本地对话",
                icon="question"
            )
            if choice:
                self.create_new_conversation_with_model("cloud")
            else:
                self.create_new_conversation_with_model("local")
            return

        # ========== 根据当前对话获取客户端 ==========
        conv = self.conversations.get(self.current_conv_id, {})
        model_type = conv.get("model_type", "cloud")

        if model_type == "cloud":
            client = self.cloud_client
            model_name = "deepseek-chat"
            if not client:
                messagebox.showerror("错误", "云端 API 未配置，请先设置 API Key")
                return
        else:
            client = self.local_client
            model_name = self.local_model_name
            if not client:
                messagebox.showerror("错误", "本地 Ollama 未连接，请确保 Ollama 正在运行")
                return
        # ==========================================

        user_msg = self.user_input.get(1.0, tk.END).strip()
        if not user_msg and not self.pending_files:
            return

        self.send_btn.set_text("⏹️ 停止")
        self.is_generating = True

        file_content = ""
        if self.pending_files:
            for f in self.pending_files:
                try:
                    content = self.read_file_content(f)
                    file_content += f"\n\n【文件：{os.path.basename(f)}】\n{content}\n"
                except:
                    file_content += f"\n\n【文件：{os.path.basename(f)}】\n读取失败\n"
            self.clear_pending_files()

        full_msg = user_msg
        if file_content:
            full_msg = user_msg + "\n\n" + file_content if user_msg else file_content

        self.user_input.delete(1.0, tk.END)
        self.add_chat_message("用户", full_msg)

        conv_data = self.conversations.get(self.current_conv_id, {})
        history = conv_data.get("messages", [])[:-1]

        def stream_response(retry_count=0):
            try:
                messages = [{"role": "system", "content": self.get_system_prompt()}]
                for msg in history:
                    messages.append({"role": msg["role"], "content": msg["content"]})
                messages.append({"role": "user", "content": full_msg})

                response = client.chat.completions.create(
                    model=model_name,
                    messages=messages,
                    stream=True,
                    timeout=60
                )

                self.current_stream_response = response
                full_response = ""
                finish_reason = None
                for chunk in response:
                    if not self.is_generating:
                        break
                    if chunk.choices[0].delta.content:
                        content = chunk.choices[0].delta.content
                        full_response += content
                        self.root.after(0, lambda c=content: self.append_to_chat(c))
                    if chunk.choices[0].finish_reason:
                        finish_reason = chunk.choices[0].finish_reason
                self.root.after(0, lambda: self._finish_stream_response(full_response, finish_reason))
            except Exception as e:
                error_msg = str(e)
                if (
                        "incomplete chunked read" in error_msg or "peer closed connection" in error_msg or "Connection error" in error_msg) and retry_count < 3:
                    self.root.after(0, lambda: self.add_chat_message("系统",
                                                                     f"网络连接中断，正在重试 ({retry_count + 1}/3)..."))
                    self.root.after(2000, lambda: stream_response(retry_count + 1))
                    return
                else:
                    self.root.after(0, lambda: self.add_chat_message("系统", f"调用失败：{e}"))
                    self.root.after(0, lambda: messagebox.showerror("错误", f"调用失败：{e}"))
            finally:
                self.root.after(0, lambda: self._reset_generating_state())

        threading.Thread(target=lambda: stream_response(), daemon=True).start()

    def stop_generation(self):
        self.is_generating = False
        self.current_stream_response = None
        self.add_chat_message("系统", "⏸️ 已停止生成")
        self._reset_generating_state()

    def _finish_stream_response(self, full_response, finish_reason):
        try:
            self.chat_display.configure(state=tk.NORMAL)
            self.chat_display.insert(tk.END, "\n\n")
            self.chat_display.configure(state=tk.DISABLED)
        except:
            pass
        if full_response and self.current_conv_id:
            conv = self.conversations.get(self.current_conv_id)
            if conv:
                conv["messages"].append({"role": "assistant", "content": full_response})
                self.save_conversations()
                if finish_reason == "length":
                    self.show_continue_button()

    def _reset_generating_state(self):
        self.is_generating = False
        self.current_stream_response = None
        self.send_btn.set_text("发送")

    def show_continue_button(self):
        if hasattr(self, 'continue_btn_frame') and self.continue_btn_frame:
            self.continue_btn_frame.destroy()
        self.continue_btn_frame = tk.Frame(self.user_input.master, bg=self.theme["accent_light"])
        self.continue_btn_frame.pack(fill=tk.X, padx=5, pady=(0, 5))
        btn = tk.Button(
            self.continue_btn_frame,
            text="⏩ AI 回复被截断，点击继续生成",
            command=self.continue_generation,
            bg=self.theme["accent"],
            fg="white",
            relief="flat",
            padx=10,
            pady=5,
            cursor="hand2"
        )
        btn.pack(fill=tk.X)

    def continue_generation(self, retry_count=0):
        if hasattr(self, 'continue_btn_frame') and self.continue_btn_frame:
            self.continue_btn_frame.destroy()
        if not self.current_conv_id:
            messagebox.showwarning("警告", "没有正在进行的对话")
            return
        if not self.init_api_client():
            messagebox.showerror("错误", "请先配置 API Key！")
            self.setup_api_key()
            return
        conv = self.conversations.get(self.current_conv_id, {})
        messages = conv.get("messages", [])
        last_ai_index = -1
        last_ai_content = ""
        for i, msg in enumerate(messages):
            if msg.get("role") == "assistant":
                last_ai_index = i
                last_ai_content = msg.get("content", "")
        if not last_ai_content:
            messagebox.showwarning("警告", "没有找到可继续的回复")
            return
        self.send_btn.set_text("⏹️ 停止")
        self.is_generating = True
        self.add_chat_message("系统", "正在继续生成...")

        def stream_continue():
            try:
                messages_for_api = [{"role": "system", "content": self.get_system_prompt()}]
                for msg in messages:
                    messages_for_api.append({"role": msg["role"], "content": msg["content"]})
                response = self.client.chat.completions.create(
                    model=self.current_model,
                    messages=messages_for_api,
                    stream=True,
                    timeout=60
                )
                self.current_stream_response = response
                new_content = ""
                finish_reason = None
                for chunk in response:
                    if not self.is_generating:
                        break
                    if chunk.choices[0].delta.content:
                        content = chunk.choices[0].delta.content
                        new_content += content
                        self.root.after(0, lambda c=content: self.append_to_chat(c))
                    if chunk.choices[0].finish_reason:
                        finish_reason = chunk.choices[0].finish_reason
                if new_content:
                    messages[last_ai_index]["content"] = last_ai_content + new_content
                    self.save_conversations()
                self.root.after(0, lambda: self._finish_continue(finish_reason))
            except Exception as e:
                error_msg = str(e)
                if ("incomplete chunked read" in error_msg or "peer closed connection" in error_msg or "Connection error" in error_msg) and retry_count < 3:
                    self.root.after(0, lambda: self.add_chat_message("系统", f"网络连接中断，正在重试 ({retry_count + 1}/3)..."))
                    self.root.after(2000, lambda: self.continue_generation(retry_count + 1))
                    return
                else:
                    self.root.after(0, lambda: self.add_chat_message("系统", f"继续生成失败：{e}"))
                    self.root.after(0, lambda: messagebox.showerror("错误", f"继续生成失败：{e}"))
            finally:
                self.root.after(0, lambda: self._reset_generating_state())

        threading.Thread(target=stream_continue, daemon=True).start()

    def _finish_continue(self, finish_reason):
        try:
            self.chat_display.configure(state=tk.NORMAL)
            self.chat_display.insert(tk.END, "\n\n")
            self.chat_display.configure(state=tk.DISABLED)
        except:
            pass
        if finish_reason == "length":
            self.show_continue_button()
        else:
            self.add_chat_message("系统", "✅ 生成完成")

    def change_mode(self):
        self.current_mode = self.mode_var.get()

    def get_system_prompt(self):
        prompts = {
            "通用助手": "你是一个有用的智能助手。",
            "代码专家": "你是一个专业的编程专家，擅长多种编程语言，能够提供代码示例、调试建议和最佳实践。",
            "写作助手": "你是一个专业的写作助手，擅长润色文章、改进表达、纠正语法错误。",
            "翻译助手": "你是一个专业的翻译专家，能够进行准确、流畅的多语言翻译。",
            "学习导师": "你是一个耐心的学习导师，擅长用通俗易懂的方式解释复杂概念。"
        }
        return prompts.get(self.current_mode, prompts["通用助手"])

    def set_theme(self, theme_name):
        if theme_name == "light":
            self.current_theme = "light"
            self.theme = LIGHT_THEME
        else:
            self.current_theme = "dark"
            self.theme = DARK_THEME
        config = load_config()
        config["theme"] = self.current_theme
        save_config(config)
        self.apply_theme()

    def rename_file(self):
        selection = self.file_tree.selection()
        if not selection:
            return
        item = selection[0]
        values = self.file_tree.item(item, "values")
        if not values or values[1] != "file":
            return
        old_path = values[0]
        old_name = os.path.basename(old_path)
        new_name = simpledialog.askstring("重命名文件", "请输入新文件名（包含扩展名）：", initialvalue=old_name, parent=self.root)
        if new_name and new_name.strip() and new_name != old_name:
            new_path = os.path.join(os.path.dirname(old_path), new_name.strip())
            try:
                os.rename(old_path, new_path)
                self.refresh_file_tree()
                self.add_chat_message("系统", f"文件已重命名：{old_name} → {new_name}")
            except Exception as e:
                messagebox.showerror("错误", f"重命名失败：{e}")

    def delete_file(self):
        selection = self.file_tree.selection()
        if not selection:
            return
        item = selection[0]
        values = self.file_tree.item(item, "values")
        if not values or values[1] != "file":
            return
        file_path = values[0]
        file_name = os.path.basename(file_path)
        if messagebox.askyesno("确认删除", f"确定要删除文件「{file_name}」吗？\n此操作不可恢复！"):
            try:
                os.remove(file_path)
                self.refresh_file_tree()
                self.add_chat_message("系统", f"已删除文件：{file_name}")
            except Exception as e:
                messagebox.showerror("错误", f"删除失败：{e}")

    def show_file_context_menu(self, event):
        rowid = self.file_tree.identify_row(event.y)
        if rowid:
            self.file_tree.selection_set(rowid)
            values = self.file_tree.item(rowid, "values")
            if values and len(values) > 1 and values[1] == "file":
                self.file_context_menu.post(event.x_root, event.y_root)

    def refresh_file_tree(self):
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)
        self.add_node("", self.root_dir)

    def add_node(self, parent, path):
        try:
            name = os.path.basename(path)
            if parent == "":
                name = os.path.basename(path) or path
            if os.path.isdir(path):
                icon = self.get_icon("folder", "📂")
                if icon:
                    node = self.file_tree.insert(parent, "end", text=f" {name}", open=False, values=[path, "dir"], image=icon)
                else:
                    node = self.file_tree.insert(parent, "end", text=f"📂 {name}", open=False, values=[path, "dir"])
                try:
                    for item in sorted(os.listdir(path)):
                        if not item.startswith('.'):
                            self.add_node(node, os.path.join(path, item))
                except PermissionError:
                    pass
            else:
                ext = os.path.splitext(name)[1].lower()
                if ext in ['.txt', '.md', '.py', '.json', '.docx', '.xml', '.html', '.css', '.js', '.csv']:
                    icon_name = "file"
                    default_emoji = "📄"
                    if ext == '.md':
                        icon_name = "markdown"
                        default_emoji = "📝"
                    elif ext == '.py':
                        icon_name = "python"
                        default_emoji = "🐍"
                    elif ext == '.json':
                        icon_name = "json"
                        default_emoji = "🔧"
                    elif ext == '.docx':
                        default_emoji = "📃"
                    icon = self.get_icon(icon_name, default_emoji)
                    if icon:
                        self.file_tree.insert(parent, "end", text=f" {name}", values=[path, "file"], image=icon)
                    else:
                        self.file_tree.insert(parent, "end", text=f"{default_emoji} {name}", values=[path, "file"])
        except Exception as e:
            print(f"Error: {e}")

    def on_file_double_click(self, event):
        selection = self.file_tree.selection()
        if not selection:
            return
        item = selection[0]
        values = self.file_tree.item(item, "values")
        if not values:
            return
        path, type_ = values
        if type_ == "file":
            self.doc_editor.new_tab(filepath=path)

    def open_file_dialog(self):
        filepath = filedialog.askopenfilename(initialdir=self.root_dir,
                                              filetypes=[("文本文件", "*.txt"), ("Markdown", "*.md"),
                                                         ("Word文档", "*.docx"), ("Python", "*.py"),
                                                         ("所有文件", "*.*")])
        if filepath:
            self.doc_editor.new_tab(filepath=filepath)

    def change_root_dir(self):
        new_dir = filedialog.askdirectory(title="选择笔记文件夹")
        if new_dir:
            self.root_dir = new_dir
            self.refresh_file_tree()
            self.add_chat_message("系统", f"已切换到目录：{new_dir}")

    def setup_api_key(self):
        current_key = get_api_key()
        display_key = current_key[:12] + "..." if len(current_key) > 12 else (current_key if current_key else "未设置")
        new_key = simpledialog.askstring("设置 API Key",
                                         f"当前 Key：{display_key}\n\n请输入新的 DeepSeek API Key：\n（获取地址：platform.deepseek.com）",
                                         parent=self.root)
        if new_key:
            set_api_key(new_key)
            self.init_api_client()
            self.add_chat_message("系统", "✅ API Key 已更新！")
            messagebox.showinfo("成功", "API Key 已保存！")

    def show_about(self):
        about_text = f"""DeepSeek Note v15.0

一个简洁的本地笔记工具 + DeepSeek AI 助手

🐋 品牌色：DeepSeek Blue {DEEPSEEK_BLUE}

功能：
• 🌞/🌙 日间/夜间主题切换
• 💬 对话历史管理（重命名/置顶/删除）
• 📁 文件边栏管理（重命名/删除）
• 📝 标签页编辑器（支持 .txt 和 .docx）
• 🤖 AI 文档编译（8种操作）
• 📄 右键编辑器生成文档（自动写入）
• 💬 DeepSeek AI 对话（5种模式，流式输出）
• 🖱️ 所有分隔线都可拖动调整大小
• 📎 拖拽文件预读 + 独立引用文件按钮
• 🔌 支持本地 Ollama 模型
• 📁 折叠侧边栏

快捷键：
• Ctrl+N：新建笔记（选择 .txt 或 .docx）
• Ctrl+S：保存文档
• Ctrl+W：关闭标签页
• F5：刷新文件树

数据完全保存在本地"""
        messagebox.showinfo("关于 DeepSeek Note", about_text)

    def on_closing(self):
        for tab_id, tab in self.doc_editor.tabs.items():
            if tab["modified"]:
                if messagebox.askyesno("保存", f"文档「{tab['path'] or '未命名'}」未保存，是否保存？"):
                    self.doc_editor.save_tab(tab_id)
                break
        self.save_conversations()
        self.root.destroy()


if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = DeepSeekNote(root)
    root.mainloop()