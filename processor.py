import os
import re

class DataProcessor:
    @staticmethod
    def _get_col_index(df, col_identifier):
        col_str = str(col_identifier).strip()
        if col_str in df.columns:
            return df.columns.get_loc(col_str)
        if len(col_str) == 1 and 'A' <= col_str.upper() <= 'Z':
            return ord(col_str.upper()) - ord('A')
        try:
            return int(col_str)
        except:
            return col_identifier

    @staticmethod
    def _clean_val(val):
        if val is None or str(val).lower() == 'nan':
            return ""
        s = str(val).strip()
        if s.endswith('.0'):
            s_no_dot = s[:-2]
            if s_no_dot.isdigit():
                return s_no_dot
        return s

    @staticmethod
    def read_file(file_path, skip_header=True):
        import pandas as pd
        ext = os.path.splitext(file_path)[-1].lower()
        if ext == '.csv':
            try:
                df = pd.read_csv(file_path, header=0 if skip_header else None)
            except:
                df = pd.read_csv(file_path, encoding='gbk', header=0 if skip_header else None)
        else:
            df = pd.read_excel(file_path, header=0 if skip_header else None)
        return df

    @staticmethod
    def match_all_data(df, search_cols, match_cols, feishu_messages, threshold=80, progress_callback=None, stop_event=None):
        try:
            from rapidfuzz import fuzz
        except ImportError:
            from fuzzywuzzy import fuzz
            
        results = []
        # 去重并预处理消息源，减少比对次数
        feishu_corpus = list(set(m.strip() for m in feishu_messages if m))
        target_threshold = int(threshold)

        try:
            search_idxs = [DataProcessor._get_col_index(df, c) for c in search_cols]
            match_idxs = [DataProcessor._get_col_index(df, c) for c in match_cols]
        except Exception as e:
            raise Exception(f"列配置错误: {e}")

        total_rows = len(df)
        success_count = 0
        fail_count = 0

        for i, (idx, row) in enumerate(df.iterrows()):
            # 检查停止信号
            if stop_event and stop_event.is_set():
                break
                
            if progress_callback: progress_callback((i + 1) / total_rows)

            try:
                search_cell_values = [row.iloc[x] if isinstance(x, int) else row[x] for x in search_idxs]
                s_vals_cleaned = [DataProcessor._clean_val(v) for v in search_cell_values]
                s_vals_cleaned = [v for v in s_vals_cleaned if v]

                match_cell_values = [row.iloc[x] if isinstance(x, int) else row[x] for x in match_idxs]
                m_vals_cleaned = [DataProcessor._clean_val(v) for v in match_cell_values]

                if not s_vals_cleaned:
                    results.append(search_cell_values + match_cell_values + [0]*len(match_cols) + ["跳过", ""])
                    continue

                # 性能优化：先通过简单的关键词过滤缩小范围
                related_messages = [m for m in feishu_corpus if all(sv in m for sv in s_vals_cleaned)]
                
                if not related_messages:
                    results.append(search_cell_values + match_cell_values + [0]*len(match_cols) + ["不通过", ""])
                    fail_count += 1
                    continue

                best_column_scores = [0] * len(match_cols)
                best_overall_score = -1
                best_msg = related_messages[0]

                for msg in related_messages:
                    current_scores = []
                    for val_cleaned in m_vals_cleaned:
                        if not val_cleaned:
                            current_scores.append(100) # 空值默认匹配成功
                            continue
                        # 使用 partial_ratio 匹配手机号或特定字段
                        score = fuzz.partial_ratio(val_cleaned, msg)
                        current_scores.append(int(score))
                    
                    avg_score = sum(current_scores) / len(current_scores)
                    if avg_score > best_overall_score:
                        best_overall_score = avg_score
                        best_msg = msg
                        best_column_scores = current_scores
                    
                    # 提前终止：如果已经达到完美匹配，不需要再看后面的消息
                    if all(s >= 100 for s in current_scores):
                        break
                    # 如果已经达到用户设定的阈值，且是单条消息，也可以考虑提前终止
                    # if all(s >= target_threshold for s in current_scores): break

                status = "通过" if all(s >= target_threshold for s in best_column_scores) else "不通过"
                if status == "通过": success_count += 1
                else: fail_count += 1

                results.append(search_cell_values + match_cell_values + best_column_scores + [status, best_msg])
            
            except Exception as e:
                err_row = (search_cell_values if 'search_cell_values' in locals() else []) + \
                          (match_cell_values if 'match_cell_values' in locals() else []) + \
                          [0]*len(match_cols) + ["异常", str(e)]
                results.append(err_row)
                fail_count += 1

        score_headers = [f"{c}匹配度" for c in match_cols]
        new_columns = list(search_cols) + list(match_cols) + score_headers + ["最终状态", "飞书原文"]
        return new_columns, results, {"total": total_rows, "success": success_count, "fail": fail_count}

    @staticmethod
    def save_styled_excel(search_count, match_count, columns, data, output_path, threshold=80):
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        
        wb = Workbook()
        ws = wb.active
        ws.title = "匹配结果"
        ws.append(columns)
        
        target_threshold = int(threshold)
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        # 居中换行样式
        wrap_alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        center_alignment = Alignment(horizontal="center", vertical="center")

        for cell in ws[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = center_alignment

        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

        score_start_idx = search_count + match_count
        status_idx = score_start_idx + match_count
        msg_col_idx = status_idx + 2 # 最后一列是飞书原文

        for r_idx, row_values in enumerate(data, start=2):
            ws.append(row_values)
            status_val = str(row_values[status_idx])
            
            # 1. 查找列上色
            search_fill = green_fill if status_val != "不通过" and status_val != "异常" else red_fill
            for c in range(1, search_count + 1):
                cell = ws.cell(row=r_idx, column=c)
                cell.fill = search_fill
                cell.border = border

            # 2. 比对列上色
            for i in range(match_count):
                try: current_score = int(row_values[score_start_idx + i])
                except: current_score = 0
                
                cell_fill = green_fill if current_score >= target_threshold else red_fill
                
                # 数据列和得分列
                for col in [search_count + i + 1, score_start_idx + i + 1]:
                    c = ws.cell(row=r_idx, column=col)
                    c.fill = cell_fill
                    c.border = border

            # 3. 状态和原文列
            for col in [status_idx + 1, status_idx + 2]:
                c = ws.cell(row=r_idx, column=col)
                c.border = border
                # 飞书原文开启自动换行
                if col == msg_col_idx:
                    c.alignment = wrap_alignment

        # 调整列宽
        for i, col_name in enumerate(columns, 1):
            col_letter = get_column_letter(i)
            if col_name == "飞书原文":
                ws.column_dimensions[col_letter].width = 60 # 给原文留出超大空间
            elif "匹配度" in col_name or "状态" in col_name:
                ws.column_dimensions[col_letter].width = 12
            else:
                ws.column_dimensions[col_letter].width = 20

        wb.save(output_path)
