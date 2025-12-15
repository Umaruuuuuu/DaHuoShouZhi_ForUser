# -*- coding: utf-8 -*-
"""
年度日记报告 GUI
使用方法: 直接运行脚本，启动时选择你的日记表格和关键词Plus表格
Excel列顺序: 日期 | 日记内容 | 星级评定 | 备注 | 重大事件
"""
import sys, os, re
from datetime import datetime, date
from collections import Counter
from tkinter import filedialog
import pandas as pd
import jieba
import matplotlib
import winsound
import os
import tkinter as tk
import random
import math
import time

matplotlib.use('TkAgg')
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.ticker import FuncFormatter  # 导入 FuncFormatter


# 设置中文字体 (保持不变)
def set_chinese_font():
    import matplotlib.font_manager as fm
    candidates = ["SimHei", "Microsoft YaHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei"]
    found = None
    for f in fm.fontManager.ttflist:
        for cand in candidates:
            if cand.lower() in f.name.lower():
                found = f.name
                break
        if found:
            break
    if found:
        plt.rcParams['font.family'] = found


# 中文字体
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei']  # 中文用微软雅黑
# 负号
plt.rcParams['axes.unicode_minus'] = True

POS_WORDS = set(
    ["开心", "快乐", "幸福", "满意", "高兴", "喜欢", "棒", "美好", "愉快", "充实", "期待", "感动", "顺利", "满意"])
NEG_WORDS = set(["难过", "悲伤", "失望", "焦虑", "痛苦", "生气", "郁闷", "委屈", "孤单", "糟糕", "烦", "失败", "崩溃"])


def parse_stars(s):
    if pd.isna(s): return None
    s = str(s).strip()
    cnt = s.count('★')
    if cnt > 0: return max(1, min(5, cnt))
    m = re.search(r'([1-5])', s)
    if m: return int(m.group(1))
    return None


def extract_first_times(text):
    """
    找到文本中所有“第一次”事件，截取从“第一次”到第一个标点符号（。！？,，）的内容，不保留标点
    """
    res = []
    for m in re.finditer(r'第一次', text):
        start = m.start()
        snippet = text[start:]
        match = re.search(r'[。！？,，]', snippet)
        if match:
            end = match.start() + start
            res.append(text[start:end].strip())  # 不包含标点
        else:
            res.append(snippet.strip())
    return res


def simple_sentiment(text):
    if not text or str(text).strip() == "": return 0.0, "平淡"
    s = 0
    t = str(text)
    for w in POS_WORDS: s += t.count(w)
    for w in NEG_WORDS: s -= t.count(w)
    norm = max(1, len(t) / 50)
    score = s / norm
    if score > 0.3:
        label = "幸福充实"
    elif score > 0.05:
        label = "较为玉玉"
    elif score < -0.3:
        label = "伤心多"
    else:
        label = "普通平淡"
    return score, label


class AnimatedTextFrame(tk.Frame):
    """
    自定义Frame，用于实现文本按句淡入（颜色渐变）和整页淡出效果
    """

    # 定义淡入/淡出的步长和持续时间
    FADE_STEPS = 10  # 颜色变化的步数 (例如 10 步)
    FADE_DELAY = 30  # 每一步之间的毫秒延迟 (例如 30ms)
    SENTENCE_INTERVAL = 800  # 句子之间等待的毫秒数

    def __init__(self, master, text_content, font_size, align, font_style, app_ref):
        super().__init__(master)
        self.app_ref = app_ref
        self.config(bg='white')

        # 容器 Frame 用于居中和管理多个 Label
        self.content_frame = tk.Frame(self, bg='white')
        self.content_frame.pack(expand=True, padx=30, pady=30)

        # 按换行符分割句子
        self.sentences = [s.strip() for s in text_content.split('\n')]
        self.sentence_labels = []
        self.current_sentence_index = 0
        self.animation_id = None

        # 预先创建所有 Label，但初始颜色设置为透明（白色）
        for sentence in self.sentences:
            if not sentence:
                # 处理连续换行导致的空行，用一个空的 Label 来占位或简单地跳过
                continue

            label = tk.Label(
                self.content_frame,
                text=sentence,
                justify='center' if align == 'center' else 'left',
                anchor='n',  # 垂直方向上从顶部开始堆叠
                font=('微软雅黑', font_size, font_style),
                bg='white',
                fg=self._get_color(0)  # 初始颜色：白色（透明）
            )
            label.pack(fill='x', expand=False, pady=5)  # 使用 pack 逐行堆叠
            self.sentence_labels.append(label)

        self.base_font_size = font_size
        self.bind("<Configure>", self._resize_font)

    def _resize_font(self, event):
        # 确保窗口高度大于0，否则会除以零或产生不合理的缩放
        if event.height == 0:
            return

        # 以高度为基准，经验值：假设 800 像素高时字体是 base_font_size
        scale = event.height / 800
        # 设置一个合理的最小尺寸，例如12
        new_size = max(12, int(self.base_font_size * scale))

        for label in self.sentence_labels:
            # 1. 获取 Label 当前的字体配置 (例如 ('微软雅黑', 18, 'bold'))
            # 注意：这里需要从 label['font'] 提取样式
            current_font_spec = label.cget("font")

            # 2. 尝试解析字体样式
            try:
                # 假设字体是 'Family Size Style' 格式
                # 例如 '微软雅黑 18 bold'
                parts = str(current_font_spec).split()
                family = parts[0]
                style = parts[2] if len(parts) > 2 else ""

                # 3. 重新配置 Label，保持 Family 和 Style，只修改 Size
                label.config(font=(family, new_size, style))

            except Exception as e:
                # 如果解析失败，回退到最简单但也最可靠的方式
                label.config(font=('微软雅黑', new_size))

    def _get_color(self, value):
        """将 0-FADE_STEPS 的值映射到白色到黑色的灰度颜色代码"""
        # value: 0 (白) 到 FADE_STEPS (黑)
        ratio = value / self.FADE_STEPS
        color_val = 255 - int(ratio * 255)  # 255 (白) 降到 0 (黑)
        hex_val = f'{color_val:02x}'
        return f'#{hex_val}{hex_val}{hex_val}'

    def start_animation(self):
        """开始按句淡入动画"""
        if self.animation_id:
            self.app_ref.root.after_cancel(self.animation_id)

        # 确保所有 Label 都在初始状态（白色）
        for label in self.sentence_labels:
            label.config(fg=self._get_color(0))

        self.current_sentence_index = 0
        self._fade_sentence(0, is_fading_in=True)

    def _fade_sentence(self, fade_value, is_fading_in, callback=None):
        """对当前句子执行一次颜色渐变步骤"""

        current_label = self.sentence_labels[self.current_sentence_index]

        if is_fading_in:
            fade_value += 1
            if fade_value <= self.FADE_STEPS:
                # 持续淡入
                current_label.config(fg=self._get_color(fade_value))
                self.animation_id = self.app_ref.root.after(self.FADE_DELAY,
                                                            lambda: self._fade_sentence(fade_value, True))
            else:
                # 当前句子淡入完成，等待一段时间后开始下一句
                self.current_sentence_index += 1
                if self.current_sentence_index < len(self.sentence_labels):
                    self.animation_id = self.app_ref.root.after(self.SENTENCE_INTERVAL,
                                                                lambda: self._fade_sentence(0, True))
                else:
                    self.animation_id = None
                    # === 关键修正：淡入动画全部完成后，通知主应用动画已结束 ===
                    self.app_ref.animate_text_frame = None
                    # =======================================================

        else:  # 整页淡出
            fade_value -= 1

            # --- 关键修正：只淡出已显示的句子 ---
            if fade_value == self.FADE_STEPS - 1:
                # 在淡出开始的第一步，强制所有已显示的句子变为完全不透明
                # 以防用户在淡入途中中断，保证它们从黑色开始淡出
                for i in range(self.sentences_to_fade):
                    self.sentence_labels[i].config(fg=self._get_color(self.FADE_STEPS))

            if fade_value >= 0:
                # 持续淡出【已显示】的句子
                for i in range(self.sentences_to_fade):
                    self.sentence_labels[i].config(fg=self._get_color(fade_value))

                self.animation_id = self.app_ref.root.after(self.FADE_DELAY,
                                                            lambda: self._fade_sentence(fade_value, False, callback))
            else:
                # 淡出完成，执行回调
                self.animation_id = None

                # 在回调前，将所有标签重置为白色（隐藏）
                for i in range(len(self.sentence_labels)):
                    self.sentence_labels[i].config(fg=self._get_color(0))

                if callback:
                    callback()

    def start_fade_out(self, callback):
        """开始整页淡出动画 (从黑到白)，完成后调用回调函数"""
        if self.animation_id:
            self.app_ref.root.after_cancel(self.animation_id)

        # 记录当前已显示句子的数量 (包括当前正在淡入的句子)
        # 如果动画正在进行，current_sentence_index 是下一句的索引。
        # 如果动画已结束，它等于句子总数。
        self.sentences_to_fade = self.current_sentence_index

        # 启动整页淡出
        self._fade_sentence(self.FADE_STEPS, is_fading_in=False, callback=callback)


# ==========================================================

# ==========================================================

class AnimatedChartFrame(tk.Frame):
    """
    自定义Frame，用于包含 AnimatedTextFrame 和 Matplotlib 图表，并按序淡入。
    先淡入文本，文本淡入完成后，再显示图表。
    """

    def __init__(self, master, text_content, chart_builder, font_size, app_ref):
        super().__init__(master)
        self.app_ref = app_ref
        self.config(bg='white')

        # 容器 Frame
        self.content_frame = tk.Frame(self, bg='white')
        self.content_frame.pack(expand=True, padx=30, pady=30)

        # 文本（淡入）
        self.text_frame = AnimatedTextFrame(
            self.content_frame,
            text_content,
            font_size,
            'center',
            'bold',
            app_ref
        )
        self.text_frame.pack(fill='x', expand=False, pady=5)

        # 图表 Frame —— 不要固定高度
        self.chart_frame = tk.Frame(self.content_frame, bg='white')
        self.chart_frame.pack(fill='both', expand=True, pady=10)

        # 占位但隐藏
        self.chart_frame.pack_propagate(True)  # 让canvas决定高度
        self.chart_frame.lower()

        # 图表构建器
        self.chart_builder = chart_builder
        self.canvas_widget = None

        self.chart_frame.bind("<Configure>", self._on_resize)

    def _on_resize(self, event):
        if not hasattr(self, 'canvas_obj') or not self.canvas_obj.figure.axes:
            return

        fig = self.canvas_obj.figure
        dpi = fig.get_dpi()

        # 1. 调整图表尺寸
        width_inch = max(event.width / dpi, 4)
        height_inch = max(event.height / dpi, 3)

        fig.set_size_inches(width_inch, height_inch)

        # 2. 核心：按高度比例缩放字体
        # 4.0 英寸是您的设计基准高度 (保持不变)
        scale = height_inch / 4.0

        # 确保字体不会缩得太小，例如最小缩放比例为 0.6
        min_scale = max(0.6, scale)

        for ax in fig.axes:

            # --- 定义文本元素的基准字体大小 (应与您图表函数中的设置匹配) ---
            base_title_size = 14
            base_label_size = 11
            base_tick_size = 10
            base_text_size = 10  # 用于 ax.text, 图例, 数据标签

            # A. 轴和标题
            ax.title.set_fontsize(base_title_size * min_scale)
            ax.xaxis.label.set_fontsize(base_label_size * min_scale)
            ax.yaxis.label.set_fontsize(base_label_size * min_scale)
            ax.tick_params(axis='both', labelsize=base_tick_size * min_scale)

            # B. 自定义文本和数据标签 (例如 build_chars_chart 和 build_sentiment_chart 里的 ax.text)
            for text in ax.texts:
                text.set_fontsize(base_text_size * min_scale)

                # C. 图例 (Legend)
            legend = ax.get_legend()
            if legend:
                # 缩放图例中的所有文本
                for text in legend.get_texts():
                    text.set_fontsize(base_text_size * min_scale)
                if legend.get_title():
                    legend.get_title().set_fontsize(base_text_size * min_scale)

            # D. 饼图标签 (build_stars_chart 里的 pie 标签)
            # 饼图的标签和百分比文本通常作为返回值存储，或作为 ax.collections 的属性
            # 这里的 ax.get_children() 方法更可靠，可以遍历所有子元素
            for child in ax.get_children():
                # 寻找饼图生成的文本元素 (autopct 和 labels)
                if isinstance(child, list) and all(isinstance(t, matplotlib.text.Text) for t in child):
                    for text in child:
                        # 检查是否是饼图的百分比或标签文本
                        if text.get_text():
                            text.set_fontsize(base_text_size * min_scale)

        # 3. 强制更新布局和重绘
        fig.tight_layout()
        self.canvas_obj.draw_idle()

    def start_animation(self):
        """开始动画：先文字淡入，文字完成后显示图表"""
        self.app_ref.animate_text_frame = self.text_frame  # 确保主应用追踪文本动画

        # 确保图表组件存在（防止多次创建）
        if not self.canvas_widget:
            self.build_chart()

        # 确保图表容器 Frame 隐藏
        # self.chart_frame.pack_forget()

        # 开始文本淡入动画
        self.text_frame.start_animation()

        # 启动图表显示检查
        self._check_text_animation_status()

    def _check_text_animation_status(self):
        """检查内部文本 Frame 的动画是否完成"""
        # 如果 self.text_frame 的动画已经结束 (即主应用不再追踪它)
        if self.app_ref.animate_text_frame is None:
            # 动画完成，显示图表
            self.show_chart()
            return

        # 动画仍在进行，继续检查
        self.app_ref.root.after(100, self._check_text_animation_status)

    def show_chart(self):
        self.chart_frame.lift()

        # ❗让 Tk 完全布局后再 draw() 就不会闪
        self.after(50, lambda: self.canvas_obj.draw())

    def start_fade_out(self, callback):
        """整页淡出：先隐藏图表，再淡出文字"""

        # 1. 隐藏图表 (模拟图表淡出)
        self.chart_frame.lower()

        # 2. 淡出文字 Frame (使用 AnimatedTextFrame 的淡出方法)
        self.app_ref.animate_text_frame = self.text_frame

        # 设置一个回调函数，确保文字淡出完成后，主应用追踪被清除
        def fade_out_complete():
            self.app_ref.animate_text_frame = None
            callback()

        self.text_frame.start_fade_out(fade_out_complete)

    def build_chart(self):
        if self.canvas_widget:
            self.canvas_widget.destroy()

        fig = self.chart_builder()
        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)

        # ❗不在这里 draw，推迟到页面出现后再 draw
        self.canvas_widget = canvas.get_tk_widget()
        self.canvas_widget.pack(fill='both', expand=True)

        plt.xticks(rotation=45)
        fig.subplots_adjust(bottom=0.32)
        plt.close(fig)

        # 保存 canvas 引用（稍后 draw）
        self.canvas_obj = canvas

class AnimatedFireworksFrame(tk.Frame):
    def __init__(self, parent, text, font_size, app):
        super().__init__(parent, bg="black")
        self.app = app
        self.canvas = tk.Canvas(self, bg="black", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)

        self.text = text
        self.font_size = font_size

        self.particles = []
        self.last_firework_time = 0
        self.running = False

        # 显示标题/文字（淡入）
        self.label = tk.Label(self, text=text, fg="white", bg="black",
                              font=("微软雅黑", font_size, "bold"))
        self.label.place(relx=0.5, rely=0.1, anchor="n")
        self.label_opacity = 0

    def start_animation(self):
        if self.running:
            return
        self.running = True

        self.fade_in_text()
        self.animate()

    def fade_in_text(self):
        # 粗暴淡入，不依赖额外库
        if self.label_opacity >= 1:
            return
        self.label_opacity += 0.05
        gray = int(self.label_opacity * 255)
        color = f"#{gray:02x}{gray:02x}{gray:02x}"
        self.label.config(fg=color)
        self.after(50, self.fade_in_text)

    def animate(self):
        if not self.running:
            return

        w = self.winfo_width()
        h = self.winfo_height()

        now = time.time()

        # 随机生成烟花（不太频繁）
        if now - self.last_firework_time > 1.2:
            self.spawn_firework(w, h)
            self.last_firework_time = now

        # 更新粒子
        alive_particles = []
        self.canvas.delete("particle")

        for p in self.particles:
            p['x'] += p['vx']
            p['y'] += p['vy']
            p['vy'] += 0.05  # 重力
            p['life'] -= 0.02

            if p['life'] > 0:
                alpha = max(0, int(p['life'] * 255))
                color = f"#{alpha:02x}{alpha:02x}{alpha:02x}"
                self.canvas.create_oval(
                    p['x'] - 2, p['y'] - 2, p['x'] + 2, p['y'] + 2,
                    fill=p['color'], outline="", tag="particle"
                )
                alive_particles.append(p)

        self.particles = alive_particles

        self.after(16, self.animate)  # 约 60fps

    def spawn_firework(self, w, h):
        # 发射点
        x = random.randint(int(w * 0.2), int(w * 0.8))
        y = random.randint(int(h * 0.2), int(h * 0.6))

        # 爆炸粒子
        for i in range(60):
            angle = random.random() * 2 * math.pi
            speed = random.uniform(1, 4)
            vx = math.cos(angle) * speed
            vy = math.sin(angle) * speed
            color = random.choice(["red", "yellow", "white", "cyan", "magenta", "orange"])
            self.particles.append({
                "x": x,
                "y": y,
                "vx": vx,
                "vy": vy,
                "life": random.uniform(0.8, 1.5),
                "color": color
            })

    def start_fade_out(self, callback):
        # 最后一页跳转时使用
        self.running = False
        callback()

class DiaryReportApp:
    def __init__(self, root, excel_path, keywords_path):
        self.root = root
        self.root.title("年度日记报告")
        try:
            self.root.state('zoomed')
        except:
            self.root.attributes('-fullscreen', True)
        self.data_loaded = False
        self.page_index = 0
        self.page_frames = []
        self.container = tk.Frame(self.root)
        self.container.pack(fill='both', expand=True)

        # ====== 新增属性来存储关键词Plus数据 ======
        self.exclude_words = set()
        self.people_map = {}  # {主词: [同义词1, 同义词2, ...]}
        self.food_map = {}
        self.game_map = {}
        # ==========================================

        # 新增：用于跟踪当前动画 Frame
        self.animate_text_frame = None

        # 在 DiaryReportApp.__init__ 中，container 创建后添加：
        button_frame = tk.Frame(self.root)
        button_frame.pack(side='bottom', fill='x')

        self.prev_btn = tk.Button(button_frame, text="上一页", command=self.prev_page)
        self.prev_btn.pack(side='left', padx=10, pady=5)

        self.next_btn = tk.Button(button_frame, text="下一页", command=self.next_page)
        self.next_btn.pack(side='right', padx=10, pady=5)

        self.load_keywords_plus(keywords_path)
        self.load_file(excel_path)

        def get_resource_path(filename):
            # 如果是 PyInstaller 的 exe（有 _MEIPASS），则用 exe 所在目录
            if hasattr(sys, '_MEIPASS'):
                base_path = os.path.dirname(sys.executable)
            else:
                base_path = os.path.dirname(os.path.abspath(__file__))
            return os.path.join(base_path, filename)

        bgm = get_resource_path("bgm.wav")
        if not os.path.exists(bgm):
            print("找不到 bgm.wav，跳过背景音乐")
        else:
            winsound.PlaySound(bgm, winsound.SND_FILENAME | winsound.SND_LOOP | winsound.SND_ASYNC)

    # 禁止文本被选中/输入
    def add_label_page(self, text_content, font_size=18, align='center', font_style='bold', chart_builder=None):
        """
        新增 chart_builder 参数，用于支持图表页。
        如果 chart_builder 不为空，则创建 AnimatedChartFrame。
        """
        if chart_builder:
            # 图表页
            frame = AnimatedChartFrame(
                self.container,
                text_content,
                chart_builder,  # 传入图表构建函数
                font_size,
                self
            )
        else:
            # 纯文本页
            frame = AnimatedTextFrame(
                self.container,
                text_content,
                font_size,
                align,
                font_style,
                self
            )
        self.page_frames.append(frame)

    def restart_report(self):
        """从最后一页返回第一页，并重新播放第一页动画"""
        # 如果第一页是动画页，需要先触发淡出
        if self.animate_text_frame:
            def do_restart():
                self.show_page(0)

            self.animate_text_frame.start_fade_out(do_restart)
        else:
            self.show_page(0)

    def show_page(self, idx):
        if not self.page_frames: return
        if idx < 0 or idx >= len(self.page_frames): return

        # 隐藏上一页
        if self.page_frames:
            self.page_frames[self.page_index].pack_forget()

        self.page_index = idx

        # === 新增：更新按钮文字 ===
        if self.page_index == len(self.page_frames) - 1:
            # 最后一页
            self.next_btn.config(text="重新查看报告", command=self.restart_report)
        else:
            # 普通页
            self.next_btn.config(text="下一页", command=self.next_page)

        current_frame = self.page_frames[idx]
        current_frame.pack(fill='both', expand=True)

        # 关键：如果是最后一页，延迟启动烟花
        if isinstance(current_frame, AnimatedFireworksFrame):
            self.root.after(150, current_frame.start_animation)
        else:
            current_frame.start_animation()

        # 检查新页面是否需要启动动画（包括纯文本页和图表页）
        # ⚠️ 关键修改：检查是否是 AnimatedTextFrame 或 AnimatedChartFrame
        if isinstance(current_frame, (AnimatedTextFrame, AnimatedChartFrame)):
            # 注意：对于 AnimatedChartFrame，它的 start_animation 内部会设置 self.animate_text_frame
            self.animate_text_frame = current_frame
            current_frame.start_animation()
        else:
            # 如果是静态页（理论上现在没有了），则清空动画 Frame 追踪
            self.animate_text_frame = None

        self.root.update_idletasks()

    def next_page(self):
        if self.animate_text_frame:
            # 当前页是动画页，触发淡出后切换
            def switch():
                self.show_page(min(self.page_index + 1, len(self.page_frames) - 1))

            self.animate_text_frame.start_fade_out(switch)
        else:
            # 静态页，直接切换
            self.show_page(min(self.page_index + 1, len(self.page_frames) - 1))

    def prev_page(self):
        if self.animate_text_frame:
            # 当前页是动画页，触发淡出后切换
            def switch():
                self.show_page(max(self.page_index - 1, 0))

            self.animate_text_frame.start_fade_out(switch)
        else:
            # 静态页，直接切换
            self.show_page(max(self.page_index - 1, 0))

    # ====== 新增：加载关键词Plus表格的方法 ======
    def load_keywords_plus(self, path):
        # ====== 新增：关键词补丁不存在时自动跳过 ======
        if not path or not os.path.exists(path):
            print("没有关键词补丁文件，将使用无补丁模式。")
            self.exclude_words = set()
            self.people_map = {}
            self.food_map = {}
            self.game_map = {}
            self.has_keywords_plus = False
            return
        # =================================================

        self.has_keywords_plus = True

        try:
            # 修改点 1：增加 header=None，确保第一行也被当作数据读取
            df = pd.read_excel(path, engine='openpyxl', header=None)
            df = df.fillna('')
        except Exception as e:
            tk.messagebox.showerror("读取错误", f"无法读取关键词Plus文件：{e}")
            return

        # 统一处理列表：将同义词映射到主词
        def build_mapping(series):
            mapping = {}  # {主词: [主词, 同义词1, ...]}
            for cell in series:
                words = [w.strip() for w in str(cell).split('/') if w.strip()]
                if not words: continue
                # 第一个词作为主词 (如 '麻麻')
                main_word = words[0]
                # 其他词作为同义词
                synonyms = words[1:]

                # 建立 主词 -> [所有形式] 的映射
                if main_word not in mapping:
                    mapping[main_word] = [main_word]

                mapping[main_word].extend(synonyms)

            return mapping

        if self.has_keywords_plus:
            # 1. 排除词 (第一列)
            self.exclude_words = set(w.strip() for w in df.iloc[:, 0].astype(str) if w.strip())

            # 2. 人物、食物、游戏 (第二、三、四列)
            self.people_map = build_mapping(df.iloc[:, 1].astype(str))
            self.food_map = build_mapping(df.iloc[:, 2].astype(str))
            self.game_map = build_mapping(df.iloc[:, 3].astype(str))

            print(f"Loaded {len(self.exclude_words)} exclude words.")
            print(f"Loaded {len(self.people_map)} people groups.")

    # ==========================================================

    def load_file(self, path):
        try:
            df = pd.read_excel(path, engine='openpyxl')
        except Exception as e:
            tk.messagebox.showerror("读取错误", f"无法读取Excel文件：{e}")
            self.root.destroy()
            return

        df = df.rename(columns={df.columns[0]: "日期", df.columns[1]: "日记内容"})
        if len(df.columns) > 2: df = df.rename(columns={df.columns[2]: "星级评定"})
        if len(df.columns) > 3: df = df.rename(columns={df.columns[3]: "备注"})
        if len(df.columns) > 4: df = df.rename(columns={df.columns[4]: "重大事件"})

        def parse_date(x):
            if pd.isna(x): return None
            if isinstance(x, (pd.Timestamp, datetime, date)): return x.date()
            s = str(x).strip()
            for fmt in ("%Y/%m/%d", "%Y-%m-%d"):
                try:
                    return datetime.strptime(s, fmt).date()
                except:
                    pass
            return None

        df['parsed_date'] = df['日期'].apply(parse_date)

        df_valid = df[~df['parsed_date'].isna()].copy()
        df_valid['content'] = (
                df_valid['日记内容'].fillna("").astype(str)
                + "\n"
                + df_valid.get('备注', "").fillna("").astype(str)
                + "\n"
                + df_valid.get('重大事件', "").fillna("").astype(str)
        )

        df_valid['chars'] = df_valid['content'].apply(lambda s: len(s))
        df_valid['stars'] = df_valid['星级评定'].apply(parse_stars)
        df_valid['sent_score'], df_valid['sent_label'] = zip(*df_valid['content'].apply(lambda t: simple_sentiment(t)))
        df_valid['month'] = df_valid['parsed_date'].apply(lambda d: d.month)
        df_valid['md_str'] = df_valid['parsed_date'].apply(lambda d: f"{d.month}月{d.day}日")
        self.df = df_valid.reset_index(drop=True)
        self.data_loaded = True
        self.prepare_report()
        self.build_pages()
        self.show_page(0)

    # ====== 新增：计算同义词组总计数的方法 ======
    def calculate_grouped_counts(self, mapping):
        """
        根据同义词映射表，计算每个主词及其同义词的总出现次数。
        返回 {主词: 总次数}
        """
        raw_texts = self.df['content'].astype(str).tolist()

        grouped_counts = Counter()

        # 从最长的词开始统计，确保不重复计数（例如 '跟妈妈' 优先于 '妈妈'）
        all_forms = []  # [(词, 主词, 长度)]
        for main_word, forms in mapping.items():
            for form in forms:
                all_forms.append((form, main_word, len(form)))

        # 按词汇长度降序，再按主词降序排列
        all_forms.sort(key=lambda x: (x[2], x[1]), reverse=True)

        # 记录文本中被标记为已计数的起始位置，防止重叠计数
        text_matches = [set() for _ in raw_texts]

        for word_form, main_word, _ in all_forms:
            # 只对长度大于1的词汇进行统计
            if len(word_form) <= 1: continue

            pattern = re.compile(re.escape(word_form))

            for i, text in enumerate(raw_texts):
                # 预处理文本
                processed_t = text.replace('\n', '').replace('\r', '')

                for match in pattern.finditer(processed_t):
                    start, end = match.span()

                    # 检查匹配位置是否与其他已计数的匹配重叠
                    is_overlap = False
                    for existing_start, existing_end in text_matches[i]:
                        # 如果当前匹配完全包含在或重叠于已有的匹配
                        if max(start, existing_start) < min(end, existing_end):
                            is_overlap = True
                            break

                    if not is_overlap:
                        grouped_counts[main_word] += 1
                        # 标记该区间为已计数 (简化标记：只记录开始和结束，后续的词在这个区间内就跳过)
                        text_matches[i].add((start, end))

        # 转换为列表，按次数降序排列
        return sorted(grouped_counts.items(), key=lambda x: x[1], reverse=True)

    # ==========================================================

    def prepare_report(self):
        df = self.df

        # -------- 完全不排序，按照你 Excel 的原顺序来 --------
        first_row_date = df['parsed_date'].iloc[0]

        # -------- 确保是 date 类型（防止 parsed_date 是字符串）--------
        if hasattr(first_row_date, 'date'):
            self.start_date = first_row_date.date()
        else:
            # 如果你的 parsed_date 已经是 date，就直接用
            self.start_date = first_row_date

        # 今日
        self.today = datetime.now().date()

        # 与第一行日期的差天数
        self.days_since_start = (self.today - self.start_date).days

        # 你原来其他统计保持不变
        self.total_days_recorded = len(df)
        self.total_chars = int(df['chars'].sum())
        self.equivalent_books = round(self.total_chars / 120000, 2)

        monthly = df.groupby('month')['chars'].sum().reindex(range(1, 13), fill_value=0)
        self.monthly_chars = monthly.to_dict()

        self.best_month = max(self.monthly_chars.items(), key=lambda x: x[1])
        self.worst_month = min(self.monthly_chars.items(), key=lambda x: x[1])

        row_long = df.loc[df['chars'].idxmax()]
        row_short = df.loc[df['chars'].idxmin()]
        self.longest_day = (row_long['parsed_date'], int(row_long['chars']), row_long['content'])
        self.shortest_day = (row_short['parsed_date'], int(row_short['chars']), row_short['content'])

        star_counts = Counter()
        for s in df['stars'].dropna():
            star_counts[s] += 1
        self.star_counts = {i: star_counts.get(i, 0) for i in range(1, 6)}

        alpha = 0.7
        beta = 0.3
        df['star_score'] = df['stars'].apply(lambda s: {1: -1.0, 2: -0.5, 3: 0, 4: 0.5, 5: 1.0}.get(s, 0))
        df['weighted_score'] = alpha * df['sent_score'] + beta * df['star_score']
        month_weighted = df.groupby('month')['weighted_score'].mean().reindex(range(1, 13), fill_value=0)
        self.month_sent = month_weighted.to_dict()
        # === 基于个体分布的情绪分层（更自然） ===
        scores = list(self.month_sent.values())

        # 分位数（1/3 和 2/3）
        low_q = pd.Series(scores).quantile(1 / 3)
        high_q = pd.Series(scores).quantile(2 / 3)

        self.month_sent_label = {}
        for m, score in self.month_sent.items():
            if score >= high_q:
                lab = "(幸福充实)"
            elif score >= low_q:
                lab = "(普通平淡)"
            else:
                lab = "(较为玉玉)"
            self.month_sent_label[m] = lab

        firsts = []
        for t in df['content']: firsts += extract_first_times(t)
        self.first_times = firsts[:50]

        # ====== 关键词统计（核心修改）======

        # 1. 扩充总停用词列表，加入用户提供的排除词
        default_stopwords = [
            # ... (原始的停用词列表，为了简洁，这里不重复贴出，请保留您原有的)
            "的", "了", "在", "是", "也", "有", "我", "就", "都", "不", "一个", "被",
            "今天", "然后", "早上", "晚上", "下午", "结果", "最后", "但是", "我们",
            "之后", "真的", "时候", "他们", "后面", "一点", "还是", "中午", "一下",
            "自己", "感觉", "可能", "什么", "很多", "一些", "比如", "这个", "那个",
            "因为", "所以", "如果", "开始", "起来", "个人", "发现", "一起", "一直",
            "没有", "就是", "不想", "看到", "午饭", "打到", "可以", "已经", "直接",
            "准备", "明天", "两个", "睡到", "根本", "吃完饭", "事情", "特别", "本来",
            "十二点", "这样", "玩到", "打完", "遇到", "于是", "立马", "还要", "突然",
            "而且", "还有", "整个", "现在", "继续", "完回", "早饭", "只能", "我要",
            "要开", "那里", "好像", "非常", "别的", "小时", "一天", "不是", "晚饭",
            "怎么", "一大", "十一", "路上", "知道", "九点", "一点", "两点", "三点",
            "四点", "五点", "六点", "七点", "八点", "十点", "一半", "十二", "第一",
            "不能", "一口", "一点多", "一会", "昨天", "有点", "十一点", "东西", "这么",
            "过去", "出去", "出来", "过来", "回来", "不知", "分钟", "不要", "心情",
            "三个", "第二", "一样", "大早", "不去", "不到", "意思", "家里", "不了",
            "周五", "好久", "时间", "问题", "十一点多", "有人", "块钱", "14", "我发",
            "的时候", "天早上", "今天早", "早上起", "跟我说", "了一下", "今天起", "打了会",
            "我们就", "了之后", "就开始", "然后就", "下午上", "家之后", "到一半", "上起来",
            "完之后", "然后我", "跟吴大", "真的很", "点了个", "真的好", "了一个", "玩了会",
            "一晚上", "去买了", "吃了个", "晚上跟", "的事情", "个小时", "但是我", "今天周",
            "今天早上", "天早上起", "早上起来", "到了十", "后开始", "最后一", "午的时", "九点多",
            "午饭吃", "今天早上起", "今天早上起来", "天早上起来", "午的时候", "了个豆", "买了点",
            "洗了个", "走了一", "都塌了", "了一会", "天都塌", "打了一", "结果我", "十二点多",
            "开始打", "二点多", "一直在", "两个人", "一起去", "睡到了", "晚上打", "了一大",
            "聊了会", "看到了", "到了之", "实在", "想着", "应该", "然后开", "中午吃", "打到了",
            "在家", "开完", "买了一", "下午的", "半小时", "玩到了", "遇到了", "二十", "其实",
            "之前", "发了", "进去", "去吃了", "在那里", "点多才", "买了个", "过去了", "晚上吃",
            "到十一点", "了一晚上", "度过", "一次", "早就", "外面", "吃完之后", "我一个",
            "喊我打", "吃完了", "出去吃", "给我发", "饭吃了", "今天的", "根本不", "今天一",
            "吃完回", "地方", "完会", "多才", "了一晚", "到十一", "吃完之", "晚上打了",
            "了会狒", "之后就", "今天是", "因为我", "死我了", "人一", "到了一", "第二天",
            "到九点", "不了了", "上打了", "上吃了", "了一点", "的感觉", "晚上又", "一小",
        ]

        # 将用户提供的排除词加入停用词
        stopwords = set(default_stopwords).union(self.exclude_words)

        raw_texts = df['content'].astype(str).tolist()

        # 2. 关键词提取逻辑（不变）
        token_counter = Counter()
        for t in raw_texts:
            toks = jieba.lcut(t)
            for w in toks:
                token_counter[w] += 1

        ngram_counter = Counter()
        MAX_NGRAM_LENGTH = 5
        MIN_NGRAM_FREQ = 5

        def generate_ngrams(text, n):
            processed_text = text.replace('\n', '').replace('\r', '')
            for i in range(len(processed_text) - n + 1):
                yield processed_text[i:i + n]

        import string
        cn_punct = "，。！？；：、“”‘’（）《》—…、·「」『』（）"
        all_punct = cn_punct + string.punctuation

        for t in raw_texts:
            if len(t) < 10: continue
            for n in range(3, MAX_NGRAM_LENGTH + 1):
                for gram in generate_ngrams(t, n):
                    cleaned_gram = gram.strip(all_punct)
                    if len(cleaned_gram) > 1 and cleaned_gram == gram:
                        if not re.search(r'[^\u4e00-\u9fa5]', cleaned_gram):
                            ngram_counter[cleaned_gram] += 1

        candidate_words_jieba = {w for w, c in token_counter.items()
                                 if w not in stopwords and len(w) > 1}
        candidate_words_ngram = {w for w, c in ngram_counter.items()
                                 if c >= MIN_NGRAM_FREQ and w not in stopwords}
        candidate_words = candidate_words_jieba.union(candidate_words_ngram)

        string_counter = Counter()
        for word in candidate_words:
            total = 0
            pattern = re.compile(re.escape(word))
            for t in raw_texts:
                processed_t = t.replace('\n', '').replace('\r', '')
                matches = pattern.findall(processed_t)
                total += len(matches)
            string_counter[word] = total

        most_common_sorted = sorted(
            string_counter.items(),
            key=lambda x: (len(x[0]), x[1]),
            reverse=True
        )

        all_keywords_length_sorted = [w for w, c in most_common_sorted]
        filtered_keywords_final = []
        is_redundant = set()

        for i in range(len(all_keywords_length_sorted)):
            current_word = all_keywords_length_sorted[i]
            if current_word in is_redundant: continue
            current_count = string_counter[current_word]

            for j in range(i + 1, len(all_keywords_length_sorted)):
                potential_sub_word = all_keywords_length_sorted[j]
                if potential_sub_word in current_word:
                    sub_word_count = string_counter[potential_sub_word]
                    if current_count >= sub_word_count:
                        is_redundant.add(potential_sub_word)
                    else:
                        is_redundant.add(current_word)
                        break

            if current_word not in is_redundant:
                filtered_keywords_final.append((current_word, current_count))

        most_common = sorted(filtered_keywords_final, key=lambda x: x[1], reverse=True)

        # 3. 统计结果保存
        self.annual_keyword = most_common[0] if most_common else ("无", 0)
        self.top100_keywords = most_common[:150]

        kw = self.annual_keyword[0]
        if kw != "无":
            kw_counts = [t.count(kw) for t in raw_texts]
            total_kw_count = sum(kw_counts)
            self.annual_keyword = (kw, total_kw_count)
            temp_df = self.df.copy().reset_index(drop=True)
            temp_df['kw_count'] = kw_counts
            idx = int(temp_df['kw_count'].idxmax())
            row = temp_df.loc[idx]
            self.kw_peak = (row['parsed_date'], int(row['kw_count']))
        else:
            self.kw_peak = (None, 0)

        # ====== 新增：计算人、食物、游戏的总次数 ======
        self.people_counts = self.calculate_grouped_counts(self.people_map)
        self.food_counts = self.calculate_grouped_counts(self.food_map)
        self.game_counts = self.calculate_grouped_counts(self.game_map)
        # ==========================================

        # 统计工作关键词（上班/加班）的出现次数
        all_text = ' '.join(self.df['日记内容'].astype(str))
        self.work_counts = {
            '上班': all_text.count('上班'),
            '加班': all_text.count('加班')
        }

    # ====== 新增：格式化输出函数 ======
    def format_grouped_list(self, grouped_counts, max_items=10):
        """将 (词, 次数) 列表格式化为文本"""
        if not grouped_counts:
            return "（暂无相关记录）"

        items = []
        for word, count in grouped_counts[:max_items]:
            items.append(f"{word}（{count}次）")

        return "、".join(items)

    def build_pages(self):
        self.page_frames.clear()

        # ... (Page 1 - Page 6 保持不变，请确保它们采用了新的加粗字体格式) ...
        # 页面1
        text0 = f"✨ {self.today.year} 年度日记总结 ✨\n\n"
        self.add_label_page(text0, font_size=24, align='center')
        text1 = f"2025的你\n\n度过了平凡坎坷又幸福充实的一年\n\n每一步都有新的风景\n每一天都是新的旅途\n\n"
        self.add_label_page(text1, font_size=18, align='center')

        # 页面2
        text2 = f"{self.start_date.month}月{self.start_date.day}日，你开始了本年日记的书写，一转眼{self.days_since_start}天过去了\n\n"
        text2 += f"这一年里\n\n一共有 {self.total_days_recorded} 天被你亲手记录了下来\n\n共计{self.total_chars}个字，相当于{self.equivalent_books}本《活着》"
        self.add_label_page(text2, font_size=18, align='center')

        # 页面3 (字数图) - 使用 AnimatedChartFrame
        text3 = f"其中\n\n{self.best_month[0]}月是你最能写的一个月，一共写了{self.best_month[1]}个字\n\n而{self.worst_month[0]}月相对惜字如金，只有{self.worst_month[1]}个字\n"

        def build_chars_chart():
            fig, ax = plt.subplots(figsize=(10, 5))
            months = list(range(1, 13))
            chars = [self.monthly_chars[m] for m in months]
            ax.plot(months, chars, marker='o')
            for x, y in zip(months, chars): ax.text(x, y + max(chars) * 0.02, str(y), ha='center', va='bottom',
                                                    fontsize=10)
            ax.set_xticks(months)
            ax.set_xlabel("月份")
            ax.set_ylabel("字数")
            ax.set_title("")
            ax.grid(True)
            return fig

        self.add_label_page(text3, font_size=18, align='center', chart_builder=build_chars_chart)

        # 页面4 (最长最短)
        text4 = f"{self.longest_day[0].month}月{self.longest_day[0].day}日，这天你的日记写了很长很长，长达{self.longest_day[1]}个字\n\n一定发生了什么令人难忘的事吧\n\n"
        text4 += f"相比之下，{self.shortest_day[0].month}月{self.shortest_day[0].day}日，你只写了{self.shortest_day[1]}个字\n\n过的平淡普通也是一种幸福"
        self.add_label_page(text4, font_size=18, align='center')

        # 页面5 (星级图) - 使用 AnimatedChartFrame
        five_star_count = self.star_counts.get(5, 0)
        most_star_count = max(self.star_counts.values())
        most_star = max(self.star_counts, key=lambda k: self.star_counts[k])
        star_label = {1: "实在是命苦啊", 2: "有点苦", 3: "过的普普通通也不算差", 4: "还算不错捏", 5: "相当高质啊"}.get(
            most_star, "")
        stars_text = (
            f"今年你一共给自己打了{five_star_count}个五星\n\n" f"其中，你给自己打的最多的是{most_star}星，一共打了{most_star_count}个，{star_label}")

        def build_stars_chart():
            fig, ax = plt.subplots(figsize=(10, 5))
            stars = list(range(1, 6))
            counts = [self.star_counts.get(s, 0) for s in stars]
            labels = [f"{s}星" for s in stars]
            colors = ['#FF9999', '#FFCC99', '#FFFF99', '#99FF99', '#99CCFF']
            ax.pie(counts, labels=labels, autopct='%1.0f%%', startangle=90, colors=colors)
            ax.set_title("")
            return fig

        self.add_label_page(stars_text, font_size=18, align='center', chart_builder=build_stars_chart)

        # 页面6 (情绪图) - 使用 AnimatedChartFrame
        best_month_num = max(self.month_sent, key=lambda m: self.month_sent[m])
        worst_month_num = min(self.month_sent, key=lambda m: self.month_sent[m])
        best_text = f"2025，你的精神状态如下\n\n"
        best_text += f"其中，{best_month_num}月是你精神状态最好的一个月，{worst_month_num}月则相对低迷"
        avg_score = sum(self.month_sent[m] for m in range(1, 13)) / 12
        if avg_score > 0.2:
            summary_text = "总体来说真是相当不错的一年呢，希望明年依旧如此！"
        elif avg_score < 0:
            summary_text = "生活有时候会给人当头一棒，但是也请不要忘记写下那些，令人感动与温暖的小瞬间呀！"
        else:
            summary_text = "今年你度过了平平无奇的一年呢，日常就是最大的奇迹！"
        label_text = best_text + "\n\n" + summary_text

        def build_sentiment_chart():
            fig, ax = plt.subplots(figsize=(10, 5))
            months = list(range(1, 13))
            scores = [self.month_sent[m] for m in months]
            ax.plot(months, scores, marker='o', linestyle='-', color='tab:blue')
            for x, y in zip(months, scores):
                label_point = self.month_sent_label[x]
                ax.text(x, y + max(scores) * 0.03, f"{label_point}\n{y:.2f}", ha='center', va='bottom', fontsize=10)
            ax.set_xticks(months)
            ax.set_xlabel("月份")
            ax.set_ylabel("精神状态分数")
            ax.set_title("")
            ax.grid(True)
            ax.yaxis.set_major_formatter(FuncFormatter(lambda val, pos: f"{val:.2f}".replace('-', '\u2212')))
            return fig

        self.add_label_page(label_text, font_size=18, align='center', chart_builder=build_sentiment_chart)

        # 页面7：第一次事件
        firsts_text = "🎉 当然，今年你在地球online上也有了一些新的成就 🎉\n\n" + "\n".join(
            self.first_times) + "\n\n离成长又近了一步呢"
        self.add_label_page(firsts_text, font_size=18, align='center')

        # ====== Page 9：年度关键词总结（文本页，使用淡入淡出动画） ======
        kw_summary_text = (
            f"2025，你的年度关键词是：\n\n"
            f" ⭐ {self.annual_keyword[0]} ⭐ \n\n"
            f"一共出现了{self.annual_keyword[1]}次\n\n"
        )

        if self.kw_peak[0]:
            kw_summary_text += (
                f"其中在{self.kw_peak[0].month}月{self.kw_peak[0].day}日，你居然在一天内提到了"
                f"{self.kw_peak[1]}次“{self.annual_keyword[0]}”\n\n"
            )

        kw_summary_text += (
            f"这是你今年日记中提及次数最多的词，它贯穿了你的日常记录\n\n"
            f"你一定很喜欢{self.annual_keyword[0]}吧"
        )

        self.add_label_page(
            kw_summary_text,
            font_size=18,
            align='center',
            font_style='bold'
        )

        # ==========================================

        # ====== Page 9：工作总结页（统一文本淡入动画） ======
        上班次数 = self.work_counts['上班']
        加班次数 = self.work_counts['加班']

        work_summary_text = (
            f"在工作上\n\n"
            f"你一共在日记中提到了 {上班次数} 次上班, {加班次数} 次加班\n\n"
            f"工作真是太苦了哇\n\n"
        )

        self.add_label_page(
            work_summary_text,
            font_size=18,
            align='center',
            font_style='bold'
        )

        if self.has_keywords_plus:
            # ====== Page 8：人物 / 食物 / 游戏 总结页（统一文本动画） ======

            people_list = self.format_grouped_list(self.people_counts)
            food_list = self.format_grouped_list(self.food_counts)
            game_list = self.format_grouped_list(self.game_counts)

            summary_text = (
                f"✨ 在生活上 ✨\n\n\n"
                f"👤 你最常提到的人：\n\n{people_list}\n\n"
                f"一段好的关系需要长久经营，新的一年也请继续和大家友好相处吧！\n\n\n"
                f"🍕 你最常提到的食物：\n\n{food_list}\n\n"
                f"真的有这么好吃吗！\n\n\n"
                f"🎮 你最常提到的游戏：\n\n{game_list}\n\n"
                f"游戏真好玩，打一辈子游戏吧！"
            )

            self.add_label_page(
                summary_text,
                font_size=18,
                align='center',
                font_style='bold'
            )

            # ==========================================

        # ====== Page 11：Top100 关键词词云图页（统一图表淡入动画） ======
        from wordcloud import WordCloud
        import matplotlib.font_manager as fm

        # word_freq = dict(self.top100_keywords)
        freq_dict = {w: c for w, c in self.top100_keywords}

        # 非线性拉伸（核心）
        scaled_freq = {
            w: int(c ** 1.3)  # 1.2~1.5 都可以试，越大差距越狠
            for w, c in freq_dict.items()
        }

        try:
            font_prop = fm.FontProperties(fname='Microsoft YaHei')
            font_path = fm.findfont(font_prop)
        except:
            font_prop = fm.FontProperties(fname='SimHei')
            font_path = fm.findfont(font_prop)

        if not font_path or font_path == plt.rcParams['font.sans-serif'][0]:
            font_path = 'C:/Windows/Fonts/simhei.ttf'

        wc = WordCloud(
            font_path=font_path,
            background_color="white",
            width=2600,
            height=1900,
            max_words=150,
            max_font_size=200,
            min_font_size=10,
            prefer_horizontal=0.9,
        )
        wc.generate_from_frequencies(scaled_freq)

        # ------- 使用 chart_builder：完全兼容你的系统 -------
        def build_wordcloud_chart():
            fig, ax = plt.subplots(figsize=(8, 6))
            ax.imshow(wc, interpolation='bilinear')
            ax.axis("off")
            return fig

        self.add_label_page(
            text_content="以下是你最常在日记中提到的词\n\n成分真是相当之复杂",
            font_size=32,
            align='center',
            font_style='bold',
            chart_builder=build_wordcloud_chart
        )

        # ==========================================

        # ====== 结尾过渡页 A ======
        end_text_a = (
            f"{self.today.year}到这里就结束啦\n\n"
            f"不知道你又实现了哪些愿望\n\n"
            f"又或是留下了哪些遗憾呢？"
        )
        # 此处调用修改后的 add_label_page，它会自动使用 AnimatedTextFrame
        self.add_label_page(end_text_a, font_size=24, align='center')

        # ====== 结尾过渡页 B ======
        end_text_b = (
            f"无论是得意还是失意\n\n"
            f"都暂且让我们打包好装进行囊"
        )
        self.add_label_page(end_text_b, font_size=24, align='center')

        # ====== 结尾过渡页 C ======
        end_text_c = f"微笑着"  # 只有一句
        self.add_label_page(end_text_c, font_size=30, align='center')

        # ====== 结尾过渡页 D ======
        end_text_d = f"对自己说一句"  # 只有一句
        self.add_label_page(end_text_d, font_size=30, align='center')

        # ====== 结尾过渡页 E (最终页) ======
        # end_text_e = f"“辛苦了！”"  # 只有一句
        # self.add_label_page(end_text_e, font_size=36, align='center')

        final_page = AnimatedFireworksFrame(self.container,
                                            "辛苦了！",
                                            36,
                                            self)
        self.page_frames.append(final_page)


def main():
    root = tk.Tk()
    root.withdraw()

    # 1. 选择日记表格
    diary_path = filedialog.askopenfilename(
        title="选择【日记内容】Excel文件",
        filetypes=[("Excel files", "*.xlsx;*.xls"), ("All files", "*.*")]
    )
    if not diary_path:
        root.destroy()
        sys.exit()

    # 2. 选择关键词Plus表格
    keywords_path = filedialog.askopenfilename(
        title="选择【关键词Plus】Excel文件 (用于排除词和同义词合并)",
        filetypes=[("Excel files", "*.xlsx;*.xls"), ("All files", "*.*")]
    )
    if not keywords_path:
        root.destroy()
        sys.exit()

    app = DiaryReportApp(root, diary_path, keywords_path)

    root.deiconify()
    root.bind("<Left>", lambda e: app.prev_page())
    root.bind("<Right>", lambda e: app.next_page())
    root.mainloop()

# =========================
#   启动前的导入窗口
# =========================
def launch_loader_ui():
    loader = tk.Tk()
    loader.title("导入数据")
    loader.geometry("600x250")

    excel_path_var = tk.StringVar()
    kw_path_var = tk.StringVar()

    def choose_excel():
        path = filedialog.askopenfilename(
            title="选择日记表格",
            filetypes=[("Excel文件", "*.xlsx *.xls")]
        )
        if path:
            excel_path_var.set(path)

    def choose_keywords():
        path = filedialog.askopenfilename(
            title="选择关键词Plus表格",
            filetypes=[("Excel文件", "*.xlsx *.xls")]
        )
        if path:
            kw_path_var.set(path)

    def start_report():
        excel = excel_path_var.get().strip()
        kw = kw_path_var.get().strip()

        # if not excel or not kw:
            # tk.messagebox.showerror("错误", "请先选择两个文件！")
            # return

        loader.destroy()  # 关闭加载窗口

        # 创建主应用窗口
        root = tk.Tk()
        app = DiaryReportApp(root, excel, kw)
        app.show_page(0)
        root.mainloop()

    # ===== 布局 =====

    tk.Label(loader, text="日记表格：").pack(anchor="w", padx=20, pady=(20, 5))
    f1 = tk.Frame(loader)
    f1.pack(fill="x", padx=20)
    tk.Entry(f1, textvariable=excel_path_var).pack(side="left", fill="x", expand=True)
    tk.Button(f1, text="浏览", command=choose_excel).pack(side="left", padx=5)

    tk.Label(loader, text="关键词补丁：").pack(anchor="w", padx=20, pady=(20, 5))
    f2 = tk.Frame(loader)
    f2.pack(fill="x", padx=20)
    tk.Entry(f2, textvariable=kw_path_var).pack(side="left", fill="x", expand=True)
    tk.Button(f2, text="浏览", command=choose_keywords).pack(side="left", padx=5)

    tk.Button(loader, text="生成报告", font=("微软雅黑", 14),
              command=start_report).pack(pady=25)

    loader.mainloop()


if __name__ == "__main__":
    launch_loader_ui()
