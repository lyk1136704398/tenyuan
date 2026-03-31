"""
TDD测试框架 - 测试excel_to_json解析结果
用于验证Excel文件解析后的分类数、柜子数、BOM数是否符合预期
"""

import json
import sys
import os
from pathlib import Path
from typing import Dict, List, Any, Optional

# 添加backend到路径
sys.path.insert(0, os.path.join(os.path.dirname(__file__), 'backend'))

from backend.core.excel_to_json import parse_excel_with_config_to_json


def analyze_parse_result(result: Dict[str, Any]) -> Dict[str, Any]:
    """
    分析解析结果，统计分类数、柜子数、BOM数
    """
    stats = {
        "total_categories": 0,
        "total_cabinets": 0,
        "total_bom_items": 0,
        "categories": []
    }
    
    if not result or "T_Category" not in result:
        return stats
    
    categories = result.get("T_Category", [])
    stats["total_categories"] = len(categories)
    
    for cat in categories:
        cat_info = {
            "name": cat.get("F_CategoryName", "Unknown"),
            "cabinet_count": 0,
            "bom_count": 0,
            "cabinets": []
        }
        
        # 统计柜子
        cabinets = cat.get("T_Cabinet", [])
        cat_info["cabinet_count"] = len(cabinets)
        stats["total_cabinets"] += len(cabinets)
        
        for cab in cabinets:
            cabinet_name = cab.get("F_CabinetName", "Unknown")
            bom_items = cab.get("T_BOM", [])
            bom_count = len(bom_items)
            
            cat_info["cabinets"].append({
                "name": cabinet_name,
                "bom_count": bom_count
            })
            cat_info["bom_count"] += bom_count
            stats["total_bom_items"] += bom_count
        
        stats["categories"].append(cat_info)
    
    return stats


def run_test(file_path: str, config: Dict[str, Any], test_name: str = "") -> Dict[str, Any]:
    """
    运行单个测试
    
    Args:
        file_path: Excel文件路径
        config: 解析配置
        test_name: 测试名称
    
    Returns:
        包含测试结果的字典
    """
    print(f"\n{'='*60}")
    print(f"测试: {test_name or file_path}")
    print(f"{'='*60}")
    
    result = {
        "test_name": test_name,
        "file_path": file_path,
        "config": config,
        "success": False,
        "error": None,
        "raw_result": None,
        "stats": None
    }
    
    try:
        # 调用解析函数
        raw_result = parse_excel_with_config_to_json(file_path, config)
        result["raw_result"] = raw_result
        result["success"] = True
        
        # 分析结果
        stats = analyze_parse_result(raw_result)
        result["stats"] = stats
        
        # 打印统计
        print(f"\n解析结果统计:")
        print(f"  - 分类数: {stats['total_categories']}")
        print(f"  - 柜子数: {stats['total_cabinets']}")
        print(f"  - BOM项数: {stats['total_bom_items']}")
        
        if stats['categories']:
            print(f"\n分类详情:")
            for cat in stats['categories']:
                print(f"  📁 {cat['name']}")
                print(f"     柜子数: {cat['cabinet_count']}, BOM数: {cat['bom_count']}")
                for cab in cat['cabinets']:
                    print(f"       📦 {cab['name']} (BOM: {cab['bom_count']}项)")
        
    except Exception as e:
        result["error"] = str(e)
        result["success"] = False
        print(f"❌ 解析失败: {e}")
    
    return result


def save_test_result(result: Dict[str, Any], output_dir: str = "test_results"):
    """
    保存测试结果到JSON文件
    """
    # 确保输出目录存在
    Path(output_dir).mkdir(parents=True, exist_ok=True)
    
    # 生成文件名
    test_name = result.get("test_name", "unknown")
    safe_name = test_name.replace(".", "_").replace(" ", "_")
    output_file = os.path.join(output_dir, f"{safe_name}_result.json")
    
    # 保存完整结果（包含raw_result）
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    
    print(f"\n✅ 完整结果已保存: {output_file}")
    
    # 同时保存一个精简版（只有统计信息）
    summary = {
        "test_name": result.get("test_name"),
        "file_path": result.get("file_path"),
        "success": result.get("success"),
        "error": result.get("error"),
        "stats": result.get("stats")
    }
    summary_file = os.path.join(output_dir, f"{safe_name}_summary.json")
    with open(summary_file, 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    
    print(f"✅ 统计摘要已保存: {summary_file}")


if __name__ == "__main__":
    # 山航济南机场测试配置
    config = {
        "category": {
            "keyword": "",
            "keyword_col": 1,
            "value_col": 1,
            "row": 6,
            "non_empty_cols": [0]
        },
        "cabinet": {
            "keyword": "柜号",
            "row": 11,
            "rows": [11],
            "allFields": ["柜号:Z-ZAP1", "数量:1"],
            "fieldMapping": {
                "柜号": {"value": "Z-ZAP1", "row": 11, "col": 1},
                "型号": {"value": "", "row": None, "col": None},
                "名称": {"value": "", "row": None, "col": None},
                "备注": {"value": "", "row": None, "col": None},
                "尺寸": {"value": "", "row": None, "col": None},
                "数量": {"value": "1", "row": 11, "col": 5},
                "单位": {"value": "", "row": None, "col": None},
                "图号": {"value": "", "row": None, "col": None}
            },
            "matchedCols": [1, 5]
        },
        "bom_header": {
            "row": 12,
            "keywords": ["元件名称", "型号规格", "单位"],
            "columns": ["序号", "元件名称", "型号规格", "单位", "数量", "单价", "金额", "厂商"],
            "originalRow": ["序号", "元件名称", "型号规格", "单位", "数量", "单价", "金额", "厂商"]
        },
        "column_mapping": {
            "元件名称": '{"name":"元件名称","index":1}',
            "型号规格": '{"name":"型号规格","index":2}',
            "单位": '{"name":"单位","index":3}',
            "数量": '{"name":"数量","index":4}',
            "单价": '{"name":"单价","index":5}',
            "总价": '{"name":"金额","index":6}',
            "生产厂家": '{"name":"厂商","index":7}',
            "备注": "",
            "物料编码": "",
            "产地": ""
        },
        "skip_row_keywords": ["小计", "合计", "总计", "费", "税金", "利润"],
        "cabinet_start_keywords": [],
        "sheet_name": "明细表",
        "baseline_sheet_name": "明细表",
        "apply_all_sheets": True,
        "name": "山航济南机场新基地建设项目(一期)",
        "description": ""
    }
    
    # 测试文件路径
    test_file = "temp/山航济南机场新基地建设项目(一期).xlsx"
    
    # 运行测试
    result = run_test(test_file, config, "山航济南机场新基地建设项目(一期)")
    
    # 保存结果
    save_test_result(result)
    
    # 打印最终结果
    print(f"\n{'='*60}")
    print("最终统计:")
    print(f"{'='*60}")
    if result["stats"]:
        stats = result["stats"]
        print(f"分类数: {stats['total_categories']}")
        print(f"柜子数: {stats['total_cabinets']}")
        print(f"BOM项数: {stats['total_bom_items']}")
