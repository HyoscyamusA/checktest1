import os
import json
import threading
from glob import glob
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from docx import Document
from docxtpl import DocxTemplate
from openai import OpenAI


class SchemaApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AI 检测报告自动生成工具 v1.1")
        self.root.geometry("650x620")

        # 设置样式
        style = ttk.Style()
        style.theme_use("clam")

        self.create_widgets()

    def create_widgets(self):
        # ---- API 配置区域 ----
        api_frame = ttk.LabelFrame(self.root, text=" 1. AI 接口配置 ")
        api_frame.pack(fill="x", padx=15, pady=10)

        ttk.Label(api_frame, text="API Key:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.ent_key = ttk.Entry(api_frame, show="*", width=50)
        self.ent_key.grid(row=0, column=1, padx=5, pady=5)
        self.ent_key.insert(0, "sk-xxxxxxxxxxxxxxxxxxxx")  # 替换为你的真实Key

        ttk.Label(api_frame, text="Base URL:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.ent_url = ttk.Entry(api_frame, width=50)
        self.ent_url.grid(row=1, column=1, padx=5, pady=5)
        self.ent_url.insert(0, "https://api.siliconflow.cn/v1")

        # 【此处已升级为可选择、可输入的下拉框】
        ttk.Label(api_frame, text="模型名称:").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        self.ent_model = ttk.Combobox(api_frame, width=47)
        self.ent_model['values'] = (
            "deepseek-ai/DeepSeek-V3",
            "deepseek-ai/DeepSeek-R1",
            "Qwen/Qwen2.5-7B-Instruct",
            "Qwen/Qwen2.5-72B-Instruct",
            "THUDM/glm-4-9b-chat"
        )
        self.ent_model.current(0)  # 默认选中第一个
        self.ent_model.grid(row=2, column=1, padx=5, pady=5)

        # ---- 文件选择区域 ----
        file_frame = ttk.LabelFrame(self.root, text=" 2. 文件与路径选择 ")
        file_frame.pack(fill="x", padx=15, pady=10)

        ttk.Label(file_frame, text="检测报告 (Word):").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.ent_report = ttk.Entry(file_frame, width=40)
        self.ent_report.grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(file_frame, text="浏览...", command=self.select_report).grid(row=0, column=2, padx=5, pady=5)

        ttk.Label(file_frame, text="模板文件夹:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.ent_template_dir = ttk.Entry(file_frame, width=40)
        self.ent_template_dir.grid(row=1, column=1, padx=5, pady=5)
        ttk.Button(file_frame, text="浏览...", command=self.select_template_dir).grid(row=1, column=2, padx=5, pady=5)

        ttk.Label(file_frame, text="结果输出目录:").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        self.ent_output_dir = ttk.Entry(file_frame, width=40)
        self.ent_output_dir.grid(row=2, column=1, padx=5, pady=5)
        ttk.Button(file_frame, text="浏览...", command=self.select_output_dir).grid(row=2, column=2, padx=5, pady=5)

        # ---- 操作与日志 ----
        btn_run = ttk.Button(self.root, text="🚀 开始自动化处理", command=self.start_process_thread)
        btn_run.pack(pady=10)

        log_frame = ttk.LabelFrame(self.root, text=" 运行日志 ")
        log_frame.pack(fill="both", expand=True, padx=15, pady=10)
        self.txt_log = ScrolledText(log_frame, height=12, bg="#f5f5f5")
        self.txt_log.pack(fill="both", expand=True, padx=5, pady=5)

    def select_report(self):
        path = filedialog.askopenfilename(filetypes=[("Word文件", "*.docx")])
        if path: self.ent_report.delete(0, tk.END); self.ent_report.insert(0, path)

    def select_template_dir(self):
        path = filedialog.askdirectory()
        if path: self.ent_template_dir.delete(0, tk.END); self.ent_template_dir.insert(0, path)

    def select_output_dir(self):
        path = filedialog.askdirectory()
        if path: self.ent_output_dir.delete(0, tk.END); self.ent_output_dir.insert(0, path)

    def log(self, message):
        self.txt_log.insert(tk.END, message + "\n")
        self.txt_log.see(tk.END)

    def start_process_thread(self):
        threading.Thread(target=self.process, daemon=True).start()

    def process(self):
        api_key = self.ent_key.get().strip()
        base_url = self.ent_url.get().strip()
        model = self.ent_model.get().strip()  # 同样可以通过 .get() 获取当前选中的模型
        report_path = self.ent_report.get().strip()
        template_dir = self.ent_template_dir.get().strip()
        output_dir = self.ent_output_dir.get().strip()

        if not all([api_key, report_path, template_dir, output_dir]):
            messagebox.showerror("错误", "请填写所有必要的配置和路径！")
            return

        try:
            self.log(f"正在初始化 AI 客户端 [当前模型: {model}]...")
            client = OpenAI(api_key=api_key, base_url=base_url)

            self.log("正在读取检测报告文本...")
            doc = Document(report_path)
            text = "\n".join([p.text for p in doc.paragraphs])

            self.log("正在请求 AI 进行数据分析与国标合规查询...")
            prompt = f"""
            请从以下检测报告中提取：1.检验项目(project) 2.数据/检测值(value) 3.依据的国标/标准编号(standard)。
            同时，根据你的知识库，搜索并提供该国标对应的标准名称及核心合格指标说明(standard_desc)。
            请严格以纯 JSON 格式返回，不要包含 Markdown 的 ```json 标记。
            格式示例：{{"project": "抗拉强度", "value": "450MPa", "standard": "GB/T 228.1", "standard_desc": "金属材料拉伸试验标准，合格判定通常取决于材料牌号"}}
            报告文本：{text}
            """

            response = client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}]
            )

            ai_res = response.choices[0].message.content.strip()
            if ai_res.startswith("```"):
                ai_res = ai_res.split("\n", 1)[1].rsplit("\n", 1)[0]

            data = json.loads(ai_res)
            self.log(f"AI 提取成功：项目->{data.get('project')}, 标准->{data.get('standard')}")

            self.log("正在模板文件夹中搜索对应模板...")
            templates = glob(os.path.join(template_dir, "*.docx"))
            matched_template = None

            for t in templates:
                filename = os.path.basename(t)
                if data['project'] in filename or data['standard'] in filename:
                    matched_template = t
                    break

            if not matched_template:
                if templates:
                    matched_template = templates[0]
                    self.log(f"⚠️ 未找到完美匹配的模板，默认选用第一个模板: {os.path.basename(matched_template)}")
                else:
                    raise FileNotFoundError("模板文件夹内没有找到任何 .docx 文件！")
            else:
                self.log(f"🎯 成功匹配到模板: {os.path.basename(matched_template)}")

            self.log("正在生成最终报告...")
            tpl = DocxTemplate(matched_template)
            tpl.render(data)

            out_path = os.path.join(output_dir, f"智能动态报告_{data['project']}.docx")
            tpl.save(out_path)

            self.log(f"✅ 处理完成！文件已保存至：{out_path}")
            messagebox.showinfo("成功", f"报告生成成功！\n文件保存在：{out_path}")

        except Exception as e:
            self.log(f"❌ 发生错误: {str(e)}")
            messagebox.showerror("错误", f"处理失败: {str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = SchemaApp(root)
    root.mainloop()