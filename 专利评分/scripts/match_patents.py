# -*- coding: utf-8 -*-
"""
专利清单与专利评分匹配脚本
将各机构的专利清单与其法律技术、经济市场评分进行匹配，计算总评分。

用法:
    python match_patents.py <base_dir>

目录结构:
    <base_dir>/
    ├── 专利清单/          # 各机构专利清单 .xlsx/.XLSX
    └── 专利评分结果/      # 各机构评分文件，含法律技术和经济市场

评分文件命名规则:
    机构简称-子集后缀-法律技术.xlsx
    机构简称-子集后缀-经济市场.xlsx
    例如: 佛山大学-1-法律技术.xlsx, 佛山大学-1-经济市场.xlsx

总评分 = (平均法律价值 + 平均技术价值 + 平均经济价值 + 平均市场价值) / 4

输出:
    <base_dir>/匹配结果/
    └── 各机构_匹配结果.xlsx  (含"匹配结果"和"未匹配专利"两个sheet)
    └── 匹配汇总.txt
"""

import os
import re
import sys
import openpyxl
from collections import defaultdict


def extract_institution_and_suffix(filename):
    """从评分文件名中提取机构名和子集后缀"""
    name = filename.replace('.xlsx', '').replace('.XLSX', '')
    name = re.sub(r'-(法律技术|经济市场)$', '', name)
    return name


def build_institution_mapping(patent_list_dir, scoring_pairs):
    """自动构建专利清单机构名与评分文件前缀的映射"""
    patent_insts = set()
    for f in os.listdir(patent_list_dir):
        if f.endswith('.xlsx') or f.endswith('.XLSX'):
            inst = f.replace('.xlsx', '').replace('.XLSX', '')
            patent_insts.add(inst)

    score_prefixes = set(scoring_pairs.keys())
    mapping = {}
    for sp in score_prefixes:
        if sp == '未匹配':
            continue
        matched = None
        for pi in patent_insts:
            if sp == pi:
                matched = pi
                break
            if pi.startswith(sp) or sp.startswith(pi):
                matched = pi
                break
        if matched:
            mapping[matched] = sp
    return mapping


def read_patent_list(filepath):
    """读取专利清单，按 公开(公告)号 索引"""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    patents = {}
    for r in range(2, ws.max_row + 1):
        patent_num = str(ws.cell(r, 2).value).strip() if ws.cell(r, 2).value else ''
        if not patent_num:
            continue
        row_data = {}
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            row_data[headers[c - 1]] = val if val is not None else ''
        patents[patent_num] = row_data
    wb.close()
    return patents, headers


def read_scoring_file(filepath):
    """读取评分文件，返回 {专利号: {列名: 值}}"""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    scores = {}
    for r in range(2, ws.max_row + 1):
        patent_num = str(ws.cell(r, 1).value).strip() if ws.cell(r, 1).value else ''
        if not patent_num:
            continue
        row_scores = {}
        for c in range(2, ws.max_column + 1):
            col_name = headers[c - 1]
            val = ws.cell(r, c).value
            row_scores[col_name] = val if val is not None else 0
        scores[patent_num] = row_scores
    wb.close()
    return scores


def match_and_output(base_dir):
    """主流程：匹配专利清单与评分并输出结果"""
    patent_list_dir = os.path.join(base_dir, '专利清单')
    scoring_dir = os.path.join(base_dir, '专利评分结果')
    output_dir = os.path.join(base_dir, '匹配结果')
    os.makedirs(output_dir, exist_ok=True)

    if not os.path.isdir(patent_list_dir):
        print(f"ERROR: 找不到专利清单目录: {patent_list_dir}")
        return 1
    if not os.path.isdir(scoring_dir):
        print(f"ERROR: 找不到评分结果目录: {scoring_dir}")
        return 1

    # ---- 1. 收集评分文件配对 ----
    scoring_files = [f for f in os.listdir(scoring_dir) if f.endswith('.xlsx')]
    scoring_pairs = defaultdict(lambda: {'法律技术': None, '经济市场': None})

    for f in scoring_files:
        inst = extract_institution_and_suffix(f)
        if '法律技术' in f:
            scoring_pairs[inst]['法律技术'] = os.path.join(scoring_dir, f)
        elif '经济市场' in f:
            scoring_pairs[inst]['经济市场'] = os.path.join(scoring_dir, f)

    print("=== 评分文件配对 ===")
    for inst, files in scoring_pairs.items():
        lt = os.path.basename(files['法律技术']) if files['法律技术'] else 'MISSING'
        mt = os.path.basename(files['经济市场']) if files['经济市场'] else 'MISSING'
        print(f"  {inst}: 法律={lt}, 经济={mt}")

    # ---- 2. 构建机构映射 ----
    inst_mapping = build_institution_mapping(patent_list_dir, scoring_pairs)

    # ---- 3. 按机构分组评分子集 ----
    inst_groups = defaultdict(list)
    patent_list_insts = {f.replace('.xlsx', '').replace('.XLSX', ''): f
                         for f in os.listdir(patent_list_dir) if f.endswith(('.xlsx', '.XLSX'))}

    def strip_parentheses(s):
        """移除括号及其内容，用于模糊匹配"""
        return re.sub(r'[\(（][^)）]*[\)）]', '', s).strip()

    def common_prefix_len(a, b):
        """计算两个字符串的最长公共前缀长度"""
        for i, (ca, cb) in enumerate(zip(a, b)):
            if ca != cb:
                return i
        return min(len(a), len(b))

    for sp, files in scoring_pairs.items():
        # "未匹配" 特殊处理 - 优先匹配到"佛山大学"或第一个匹配的机构
        if sp == '未匹配':
            if '佛山大学' in patent_list_insts:
                inst_groups['佛山大学'].append((sp, files))
            continue

        assigned = False
        for pi in patent_list_insts:
            pi_stripped = strip_parentheses(pi)
            # 精确匹配或前后缀匹配
            if sp == pi or sp == pi_stripped:
                inst_groups[pi].append((sp, files))
                assigned = True
                break
            if sp.startswith(pi + '-') or pi.startswith(sp + '-') or sp.startswith(pi_stripped + '-'):
                inst_groups[pi].append((sp, files))
                assigned = True
                break
            if sp.startswith(pi) and sp != pi and sp[len(pi):].isdigit():
                inst_groups[pi].append((sp, files))
                assigned = True
                break
            # 去掉括号后前缀匹配
            if sp.startswith(pi_stripped) and sp != pi_stripped and sp[len(pi_stripped):].isdigit():
                inst_groups[pi].append((sp, files))
                assigned = True
                break

        # 回退：最长公共前缀 >= 6 个字符
        if not assigned:
            best_pi, best_len = None, 0
            for pi in patent_list_insts:
                pi_stripped = strip_parentheses(pi)
                cl = common_prefix_len(sp, pi_stripped)
                if cl > best_len:
                    best_len, best_pi = cl, pi
            if best_pi and best_len >= 6:
                inst_groups[best_pi].append((sp, files))
                assigned = True

        if not assigned:
            print(f"WARNING: 评分前缀 '{sp}' 未能匹配到任何机构")

    print("\n=== 机构分组 ===")
    for inst, subsets in inst_groups.items():
        print(f"  {inst}: {len(subsets)} 个评分子集 -> {[s[0] for s in subsets]}")

    # ---- 4. 逐机构处理 ----
    all_results = {}

    for inst_full_name, subsets in inst_groups.items():
        print(f"\n=== 处理: {inst_full_name} ===")

        patent_list_file = os.path.join(patent_list_dir, patent_list_insts.get(inst_full_name, ''))
        if not os.path.isfile(patent_list_file):
            print(f"  ERROR: 找不到 {inst_full_name} 的专利清单文件")
            continue

        print(f"  专利清单: {os.path.basename(patent_list_file)}")
        patents, patent_headers = read_patent_list(patent_list_file)
        print(f"  专利数量: {len(patents)}")

        # 合并所有评分子集
        all_scored_patents = set()
        combined_scores = defaultdict(lambda: {
            '平均法律价值': 0, '平均技术价值': 0,
            '平均经济价值': 0, '平均市场价值': 0,
        })

        for subset_name, files in subsets:
            if files['法律技术']:
                scores = read_scoring_file(files['法律技术'])
                print(f"  子集 {subset_name} 法律: {len(scores)} 条")
                for pn, s in scores.items():
                    combined_scores[pn].update(s)
                    all_scored_patents.add(pn)
            if files['经济市场']:
                scores = read_scoring_file(files['经济市场'])
                print(f"  子集 {subset_name} 经济: {len(scores)} 条")
                for pn, s in scores.items():
                    combined_scores[pn].update(s)
                    all_scored_patents.add(pn)

        # 计算总评分 = 四项平均
        for pn in combined_scores:
            cs = combined_scores[pn]
            try:
                legal = float(cs['平均法律价值']) if cs.get('平均法律价值') not in (None, '') else 0
                tech = float(cs['平均技术价值']) if cs.get('平均技术价值') not in (None, '') else 0
                econ = float(cs['平均经济价值']) if cs.get('平均经济价值') not in (None, '') else 0
                market = float(cs['平均市场价值']) if cs.get('平均市场价值') not in (None, '') else 0
                cs['总评分'] = round((legal + tech + econ + market) / 4, 2)
            except (ValueError, TypeError):
                cs['总评分'] = 0

        unmatched_set = set(patents.keys()) - all_scored_patents
        print(f"  有评分: {len(all_scored_patents)}, 无评分: {len(unmatched_set)}")

        # ---- 输出 ----
        output_file = os.path.join(output_dir, f'{inst_full_name}_匹配结果.xlsx')
        wb_out = openpyxl.Workbook()
        score_headers = ['平均法律价值', '平均技术价值', '平均经济价值', '平均市场价值', '总评分']
        output_headers = list(patent_headers) + score_headers

        # Sheet 1: 匹配结果
        ws_matched = wb_out.active
        ws_matched.title = '匹配结果'
        for c, h in enumerate(output_headers, 1):
            ws_matched.cell(1, c, h)

        row_idx = 2
        matched_count = 0
        for patent_num, patent_data in patents.items():
            if patent_num in combined_scores:
                for c, h in enumerate(patent_headers, 1):
                    ws_matched.cell(row_idx, c, patent_data.get(h, ''))
                scores = combined_scores[patent_num]
                ws_matched.cell(row_idx, len(patent_headers) + 1, scores.get('平均法律价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 2, scores.get('平均技术价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 3, scores.get('平均经济价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 4, scores.get('平均市场价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 5, scores.get('总评分', 0))
                matched_count += 1
                row_idx += 1

        # 孤立评分数据
        orphan_patents = all_scored_patents - set(patents.keys())
        if orphan_patents:
            print(f"  孤立评分（不在清单中）: {len(orphan_patents)} 条")
            for patent_num in orphan_patents:
                scores = combined_scores[patent_num]
                ws_matched.cell(row_idx, 2, patent_num)
                ws_matched.cell(row_idx, len(patent_headers) + 1, scores.get('平均法律价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 2, scores.get('平均技术价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 3, scores.get('平均经济价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 4, scores.get('平均市场价值', 0))
                ws_matched.cell(row_idx, len(patent_headers) + 5, scores.get('总评分', 0))
                row_idx += 1

        # Sheet 2: 未匹配专利
        if unmatched_set:
            ws_unmatched = wb_out.create_sheet('未匹配专利')
            for c, h in enumerate(patent_headers, 1):
                ws_unmatched.cell(1, c, h)
            row_idx2 = 2
            for patent_num, patent_data in patents.items():
                if patent_num in unmatched_set:
                    for c, h in enumerate(patent_headers, 1):
                        ws_unmatched.cell(row_idx2, c, patent_data.get(h, ''))
                    row_idx2 += 1

        # 保存
        try:
            wb_out.save(output_file)
        except PermissionError:
            import time
            output_file = os.path.join(output_dir, f'{inst_full_name}_匹配结果_{int(time.time())}.xlsx')
            wb_out.save(output_file)

        print(f"  匹配: {matched_count}, 未匹配: {len(unmatched_set)}")
        print(f"  已保存: {output_file}")

        all_results[inst_full_name] = {
            'matched': matched_count,
            'unmatched': len(unmatched_set),
            'total': len(patents),
            'output_file': output_file,
        }

    # ---- 5. 汇总报告 ----
    if all_results:
        summary_file = os.path.join(output_dir, '匹配汇总.txt')
        with open(summary_file, 'w', encoding='utf-8') as f:
            f.write("专利清单与评分匹配汇总\n")
            f.write("=" * 60 + "\n\n")
            f.write("总评分 = (平均法律价值 + 平均技术价值 + 平均经济价值 + 平均市场价值) / 4\n\n")

            grand_m, grand_u, grand_t = 0, 0, 0
            for inst, data in all_results.items():
                f.write(f"机构: {inst}\n")
                f.write(f"  专利总数: {data['total']}\n")
                f.write(f"  有评分: {data['matched']}（见【匹配结果】sheet）\n")
                f.write(f"  无评分: {data['unmatched']}（见【未匹配专利】sheet）\n")
                f.write(f"  结果文件: {os.path.basename(data['output_file'])}\n\n")
                grand_m += data['matched']
                grand_u += data['unmatched']
                grand_t += data['total']

            f.write("=" * 60 + "\n")
            f.write(f"总计:\n")
            f.write(f"  专利总数: {grand_t}\n")
            f.write(f"  有评分: {grand_m}\n")
            f.write(f"  无评分: {grand_u}\n")
            if grand_t > 0:
                f.write(f"  匹配率: {grand_m / grand_t * 100:.1f}%\n")

    print(f"\n{'=' * 60}")
    print(f"全部完成！结果文件夹: {output_dir}")
    for inst, data in all_results.items():
        print(f"  {inst}: {os.path.basename(data['output_file'])} ({data['matched']}匹配/{data['unmatched']}未匹配)")

    return 0


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("用法: python match_patents.py <base_dir>")
        print("  base_dir: 包含 '专利清单' 和 '专利评分结果' 子目录的根目录")
        sys.exit(1)
    sys.exit(match_and_output(sys.argv[1]))
