#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
企业级数据字典对标工具 - 图形界面版（支持系统元信息输入）
支持输入 API Key、系统名称、系统介绍，选择 Excel 文件，显示匹配日志
"""

import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
import threading
import pandas as pd
import requests
import json
import time
import re
from fuzzywuzzy import fuzz

# ==================== 全局配置 ====================
MAX_LLM_CANDIDATES = 20

# ==================== 辅助函数 ====================
def safe_str(val):
    if pd.isna(val):
        return ""
    return str(val).strip()

def normalize_str(s):
    s = safe_str(s)
    s = re.sub(r'[，,。；;：:！!？?（）()【】\[\]《》<>、\s]', '', s)
    return s.lower()

def extract_code_values(code_value_str):
    vals = safe_str(code_value_str)
    if not vals:
        return set()
    parts = re.split(r'[、,;，；\s]+', vals)
    return {p for p in parts if p}

def build_system_text(row, system_name="", system_desc=""):
    """构建系统字段的描述文本，并加入系统级别的上下文信息"""
    parts = []
    # 添加系统级上下文（如果有）
    if system_name:
        parts.append(f"【所属系统】{system_name}")
    if system_desc:
        parts.append(f"【系统描述】{system_desc}")
    table = safe_str(row.get('物理表中文名称'))
    if table:
        parts.append(f"【所在表】{table}")
    if safe_str(row.get('字段中文名称')):
        parts.append(f"字段中文名：{row['字段中文名称']}")
    if safe_str(row.get('字段英文名称')):
        parts.append(f"英文名：{row['字段英文名称']}")
    if safe_str(row.get('代码中文名称')):
        parts.append(f"关联代码集：{row['代码中文名称']}")
    if safe_str(row.get('数据类型')):
        dtype = row['数据类型']
        length = safe_str(row.get('长度'))
        dtype_str = dtype if not length else f"{dtype}({length})"
        parts.append(f"数据类型：{dtype_str}")
    return "\n".join(parts)

def build_dict_text(dict_row):
    parts = []
    if safe_str(dict_row.get('中文名称')):
        parts.append(f"字典条目：{dict_row['中文名称']}")
    if safe_str(dict_row.get('英文简称')):
        parts.append(f"英文简称：{dict_row['英文简称']}")
    if safe_str(dict_row.get('英文全称')):
        parts.append(f"英文全称：{dict_row['英文全称']}")
    if safe_str(dict_row.get('业务定义')):
        parts.append(f"业务定义：{dict_row['业务定义']}")
    if safe_str(dict_row.get('代码中文名称')):
        parts.append(f"关联代码集：{dict_row['代码中文名称']}")
    if safe_str(dict_row.get('数据类型')):
        parts.append(f"数据类型：{dict_row['数据类型']}")
    return "\n".join(parts)

def code_match_score(sys_code_name, dict_code_name, sys_code_map, dict_code_map):
    sys_set = set()
    dict_set = set()
    sys_name = safe_str(sys_code_name)
    dict_name = safe_str(dict_code_name)
    if sys_name and sys_name in sys_code_map:
        for item in sys_code_map[sys_name]:
            sys_set.update(item['value_set'])
    if dict_name and dict_name in dict_code_map:
        for item in dict_code_map[dict_name]:
            dict_set.update(item['value_set'])
    if not sys_set or not dict_set:
        return 0.0
    inter = len(sys_set & dict_set)
    union = len(sys_set | dict_set)
    return inter / union if union > 0 else 0.0

def prefilter_candidates(sys_row, dict_list, sys_code_map, dict_code_map, limit=MAX_LLM_CANDIDATES):
    scored = []
    sys_cn = normalize_str(sys_row.get('字段中文名称'))
    sys_code_name = safe_str(sys_row.get('代码中文名称'))
    for d in dict_list:
        dict_cn = normalize_str(d.get('中文名称'))
        dict_code_name = safe_str(d.get('代码中文名称'))
        name_sim = fuzz.ratio(sys_cn, dict_cn) / 100.0 if sys_cn and dict_cn else 0.0
        code_sim = code_match_score(sys_code_name, dict_code_name, sys_code_map, dict_code_map)
        quick_score = 0.6 * name_sim + 0.4 * code_sim
        scored.append((quick_score, d))
    scored.sort(key=lambda x: x[0], reverse=True)
    return [d for _, d in scored[:limit]]

def call_llm_for_match(api_key, sys_text, candidates_text, retries=3):
    url = "https://api.deepseek.com/v1/chat/completions"
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json"
    }
    prompt = f"""
你是一个专业的银行数据字典专家，现在需要将系统字段与企业级数据字典对标。请理解以下系统字段的含义（根据表名、字段名、数据类型、引用的代码等信息推测其业务用途），然后从以下候选数据字典中选出最匹配的条目。

系统字段信息：
{sys_text}

候选字典条目列表（每个条目由序号和描述组成）：
"""
    for i, ct in enumerate(candidates_text):
        prompt += f"\n[{i}] {ct}"

    prompt += """

请输出JSON格式：{"selected_index": 最佳匹配的序号, "reason": "简要理由"}。如果没有任何匹配，输出{"selected_index": -1, "reason": "无匹配"}。
只输出JSON，不要有其他内容。
"""

    payload = {
        "model": "deepseek-chat",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.1,
        "response_format": {"type": "json_object"}
    }

    for attempt in range(retries):
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=60)
            resp.raise_for_status()
            result = json.loads(resp.json()["choices"][0]["message"]["content"])
            idx = result.get("selected_index", -1)
            if isinstance(idx, int) and 0 <= idx < len(candidates_text):
                return idx, result.get("reason", "")
            return -1, "no valid index"
        except Exception as e:
            time.sleep(2)
    return -1, "call failed"

def run_matching(api_key, sys_path, dict_path, system_name, system_desc, callback_log, callback_done):
    """执行匹配，通过回调函数更新界面"""
    try:
        # 读取数据
        callback_log("读取系统字段表...")
        sys_fields = pd.read_excel(sys_path, sheet_name="字段信息")
        sys_codes = pd.read_excel(sys_path, sheet_name="代码表")
        callback_log(f"系统字段数: {len(sys_fields)}, 代码条目数: {len(sys_codes)}")

        sys_code_map = {}
        for _, row in sys_codes.iterrows():
            name = safe_str(row.get('代码中文名称'))
            if not name:
                continue
            values = extract_code_values(row.get('代码值'))
            if name not in sys_code_map:
                sys_code_map[name] = []
            sys_code_map[name].append({'value_set': values, 'meaning': safe_str(row.get('代码值含义'))})

        callback_log("读取数据字典...")
        dict_fields = pd.read_excel(dict_path, sheet_name="字典信息")
        dict_codes = pd.read_excel(dict_path, sheet_name="代码表")
        callback_log(f"字典条目数: {len(dict_fields)}, 代码条目数: {len(dict_codes)}")

        dict_code_map = {}
        for _, row in dict_codes.iterrows():
            name = safe_str(row.get('代码中文名称'))
            if not name:
                continue
            values = extract_code_values(row.get('代码值'))
            if name not in dict_code_map:
                dict_code_map[name] = []
            dict_code_map[name].append({'value_set': values, 'meaning': safe_str(row.get('代码值含义'))})

        dict_list = dict_fields.to_dict('records')
        for d in dict_list:
            d['_norm_cn'] = normalize_str(d.get('中文名称'))
            d['_text_desc'] = build_dict_text(d)

        results = []
        code_compare_details = []
        total = len(sys_fields)

        for idx, sys_row in sys_fields.iterrows():
            sys_field_cn = safe_str(sys_row.get('字段中文名称'))
            callback_log(f"处理 [{idx+1}/{total}] {sys_field_cn} ...")
            sys_text = build_system_text(sys_row, system_name, system_desc)   # 传入系统信息
            sys_norm_cn = normalize_str(sys_row.get('字段中文名称'))
            sys_code_name = safe_str(sys_row.get('代码中文名称'))

            best_match = None
            best_score = 0.0
            match_reason = ""

            # 精确匹配
            for d in dict_list:
                if sys_norm_cn and d['_norm_cn'] == sys_norm_cn:
                    best_match = d
                    best_score = 1.0
                    match_reason = "精确匹配(中文名称完全一致)"
                    break

            # 代码集匹配
            if best_match is None and sys_code_name and sys_code_name in sys_code_map and sys_code_map[sys_code_name]:
                for d in dict_list:
                    dict_code_name = safe_str(d.get('代码中文名称'))
                    if dict_code_name == sys_code_name:
                        code_sim = code_match_score(sys_code_name, dict_code_name, sys_code_map, dict_code_map)
                        if code_sim >= 0.8:
                            best_match = d
                            best_score = code_sim
                            match_reason = f"代码集匹配(Jaccard={code_sim:.2f})"
                            break

            # 本地规则（是否标志）
            if best_match is None:
                sys_cn = normalize_str(sys_row.get('字段中文名称'))
                if any(kw in sys_cn for kw in ['是否', '标志', '标识']):
                    for d in dict_list:
                        dict_cn = normalize_str(d.get('中文名称'))
                        if dict_cn == '是否标志':
                            best_match = d
                            best_score = 0.95
                            match_reason = "本地规则：字段包含“是否/标志”关键字，匹配是否标志"
                            break

            # 大模型匹配
            if best_match is None:
                candidates = prefilter_candidates(sys_row, dict_list, sys_code_map, dict_code_map, limit=MAX_LLM_CANDIDATES)
                if candidates:
                    candidates_text = [d['_text_desc'] for d in candidates]
                    selected_idx, reason = call_llm_for_match(api_key, sys_text, candidates_text)
                    if selected_idx >= 0 and selected_idx < len(candidates):
                        best_match = candidates[selected_idx]
                        best_score = 0.95
                        match_reason = f"大模型匹配: {reason}"
                    else:
                        match_reason = "大模型未匹配"
                else:
                    match_reason = "无候选条目"

            dict_id = safe_str(best_match.get('字典编号') or best_match.get('id')) if best_match else ""
            dict_cn = safe_str(best_match.get('中文名称')) if best_match else ""
            dict_type = safe_str(best_match.get('数据类型')) if best_match else ""
            dict_len = safe_str(best_match.get('长度')) if best_match else ""
            dict_scale = safe_str(best_match.get('小数位')) if best_match else ""
            dict_code_name = safe_str(best_match.get('代码中文名称')) if best_match else ""

            results.append({
                "数据库名": safe_str(sys_row.get('数据库名')),
                "物理表中文名称": safe_str(sys_row.get('物理表中文名称')),
                "物理表英文名称": safe_str(sys_row.get('物理表英文名称')),
                "字段中文名称": sys_field_cn,
                "字段英文名称": safe_str(sys_row.get('字段英文名称')),
                "数据类型": safe_str(sys_row.get('数据类型')),
                "长度": safe_str(sys_row.get('长度')),
                "小数位": safe_str(sys_row.get('小数位')),
                "代码中文名称": sys_code_name,
                "字典编号": dict_id,
                "字典中文名称": dict_cn,
                "字典数据类型": dict_type,
                "字典长度": dict_len,
                "字典小数位": dict_scale,
                "字典代码中文名称": dict_code_name,
                "匹配得分": round(best_score, 4),
                "匹配轮次": match_reason
            })

            # 代码表比对详情
            if sys_code_name and dict_code_name:
                sys_vals = set()
                for item in sys_code_map.get(sys_code_name, []):
                    sys_vals.update(item['value_set'])
                dict_vals = set()
                for item in dict_code_map.get(dict_code_name, []):
                    dict_vals.update(item['value_set'])
                if sys_vals or dict_vals:
                    inter = sys_vals & dict_vals
                    union = sys_vals | dict_vals
                    jaccard = len(inter) / len(union) if union else 0.0
                    code_compare_details.append({
                        "系统字段": sys_field_cn,
                        "匹配字典": dict_cn,
                        "系统代码中文名": sys_code_name,
                        "字典代码中文名": dict_code_name,
                        "系统代码值集合": ", ".join(sorted(sys_vals)),
                        "字典代码值集合": ", ".join(sorted(dict_vals)),
                        "交集": ", ".join(sorted(inter)),
                        "Jaccard相似度": round(jaccard, 4)
                    })

        output_path = "匹配结果_增强版.xlsx"
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            pd.DataFrame(results).to_excel(writer, sheet_name="字段匹配结果", index=False)
            if code_compare_details:
                pd.DataFrame(code_compare_details).to_excel(writer, sheet_name="代码表比对结果", index=False)

        callback_log(f"\n匹配完成！结果保存至 {output_path}")
        callback_log(f"共处理 {total} 个字段，成功匹配 {sum(1 for r in results if r['字典中文名称'])} 个。")
        callback_done(True, output_path)
    except Exception as e:
        import traceback
        error_msg = traceback.format_exc()
        callback_log(f"发生错误: {str(e)}\n{error_msg}")
        callback_done(False, None)

# ==================== GUI 界面 ====================
class MatchApp:
    def __init__(self, root):
        self.root = root
        root.title("数据字典对标工具")
        root.geometry("800x750")
        root.resizable(True, True)

        # API Key 输入框
        tk.Label(root, text="您的API Key:").pack(pady=(10,0), anchor='w', padx=10)
        self.api_key_entry = tk.Entry(root, width=80, show="*")
        self.api_key_entry.pack(pady=5, padx=10, fill='x')

        # 系统元信息输入框
        tk.Label(root, text="系统名称（可选，例如：核心系统、信贷管理系统等）:").pack(anchor='w', padx=10)
        self.system_name_entry = tk.Entry(root, width=80)
        self.system_name_entry.pack(pady=5, padx=10, fill='x')

        tk.Label(root, text="系统介绍（可选，帮助大模型理解业务语境）:").pack(anchor='w', padx=10)
        self.system_desc_text = scrolledtext.ScrolledText(root, height=4, wrap=tk.WORD, font=("Arial", 12))
        self.system_desc_text.pack(pady=5, padx=10, fill='x')

        # 系统字段文件选择
        frame_sys = tk.Frame(root)
        frame_sys.pack(pady=5, padx=10, fill='x')
        tk.Label(frame_sys, text="系统字段 Excel:").pack(side='left')
        self.sys_path_var = tk.StringVar()
        tk.Entry(frame_sys, textvariable=self.sys_path_var, width=60).pack(side='left', padx=5)
        tk.Button(frame_sys, text="浏览", command=self.select_sys_file).pack(side='left')

        # 数据字典文件选择
        frame_dict = tk.Frame(root)
        frame_dict.pack(pady=5, padx=10, fill='x')
        tk.Label(frame_dict, text="数据字典 Excel:").pack(side='left')
        self.dict_path_var = tk.StringVar()
        tk.Entry(frame_dict, textvariable=self.dict_path_var, width=60).pack(side='left', padx=5)
        tk.Button(frame_dict, text="浏览", command=self.select_dict_file).pack(side='left')

        # 开始按钮
        self.start_button = tk.Button(root, text="开始匹配", command=self.start_matching, bg="#4CAF50", fg="black", font=("Arial", 12))
        self.start_button.pack(pady=10)

        # 日志区域
        tk.Label(root, text="运行日志:").pack(anchor='w', padx=10)
        self.log_area = scrolledtext.ScrolledText(root, height=20, wrap=tk.WORD)
        self.log_area.pack(padx=10, pady=5, fill='both', expand=True)

        self.running = False

    def select_sys_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if filename:
            self.sys_path_var.set(filename)

    def select_dict_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if filename:
            self.dict_path_var.set(filename)

    def log(self, msg):
        self.log_area.insert(tk.END, msg + "\n")
        self.log_area.see(tk.END)
        self.root.update_idletasks()

    def start_matching(self):
        if self.running:
            messagebox.showwarning("提示", "匹配任务正在进行中，请稍候...")
            return
        api_key = self.api_key_entry.get().strip()
        if not api_key:
            messagebox.showerror("错误", "请输入 DeepSeek API Key")
            return
        sys_path = self.sys_path_var.get()
        if not sys_path:
            messagebox.showerror("错误", "请选择系统字段 Excel 文件")
            return
        dict_path = self.dict_path_var.get()
        if not dict_path:
            messagebox.showerror("错误", "请选择数据字典 Excel 文件")
            return

        system_name = self.system_name_entry.get().strip()
        system_desc = self.system_desc_text.get("1.0", tk.END).strip()

        self.start_button.config(state=tk.DISABLED, text="匹配中...")
        self.running = True
        self.log_area.delete(1.0, tk.END)
        self.log("开始匹配...")
        if system_name:
            self.log(f"系统名称: {system_name}")
        if system_desc:
            self.log(f"系统介绍: {system_desc}")

        def callback_log(msg):
            self.log(msg)

        def callback_done(success, output_path):
            self.running = False
            self.start_button.config(state=tk.NORMAL, text="开始匹配")
            if success:
                messagebox.showinfo("完成", f"匹配完成！结果已保存至 {output_path}")
            else:
                messagebox.showerror("错误", "匹配过程中发生错误，请查看日志。")

        thread = threading.Thread(target=run_matching, args=(api_key, sys_path, dict_path, system_name, system_desc, callback_log, callback_done))
        thread.daemon = True
        thread.start()

if __name__ == "__main__":
    root = tk.Tk()
    app = MatchApp(root)
    root.mainloop()
