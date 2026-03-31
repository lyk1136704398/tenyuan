#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""测试LLM品牌价格解析功能"""
import sys
import os
import logging
from dotenv import load_dotenv

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(levelname)s - %(name)s - %(message)s'
)

# 加载环境变量
load_dotenv()

# 添加项目根目录到路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from backend.core.brand_price_parser import parse_brand_price_text

# 测试文本（用户提供的项目答疑样例）
test_text = """
问题1：请明确动力配电、照明配电箱及控制柜部分框架断路器、塑壳断路器、微型断路器、接触器、热继电器、负荷开关等元件报价选型品牌、系列及参数，例如塑壳断路器选型分段能力等
客户答复：品牌：施耐德，塑壳断路器NSX100F TMD 50 3P3D F，微型断路器iC65N-C16A/2P，接触器、LC1D32M7C+正装辅助触点模块LADN22C，热继电器 LRD14C 
问题2：请明确电气火灾报警、消防电源监控、智能照明、应急集中电源是否报价？
客户答复：不用报价。
问题3：图纸中"CPU 配置微机型综合保护装置(电动机保护)"是否按技术规格书中的微机型智能马达控制器配置报价？
客户答复：是的，满足技术规格书要求。
问题4：控制柜中的框架断路器是否可以按固定式选型，控制器按低压柜技术规格书要求的四段保护选型？
客户答复：可以。
问题5：浪涌保护器及浪涌后备保护器请明确品牌
客户答复：国产优质品牌。
问题6：按钮、指示灯、熔断器、低压互感器、插座、变压器等是否可以采用正泰品牌产品
客户答复：可以。
高低压柜部分
问题1：清单中还有直流屏，是否需要报价？
客户答复：需要报价。
问题2：低压封闭母线槽是否需要报价？
客户答复：不需要报价。
问题3：高压的电流互感器，高压电压互感器，零序电流互感器，品牌表无要求，报价按照我们这边常用的国优品牌报价可以吗
客户答复：可以。
问题4：高压电容柜，都是成套询价的，如需报价，提供一下高压电容柜的品牌？
客户答复：国产优质品牌报价即可。
问题5：低压进线柜，图纸设计的多功能表，还设计的指针电流表，电压表，转换开关，功能重复，是否只保留多功能表，删除电流表，电压表，转换开关
客户答复：按图纸要求，后期中标后再深化。
问题6：清单中的始端箱、分线箱需要列出报价不，如报价提供品牌？
客户答复：需要报价。选用国产优质品牌。
问题7：变压器是否需要我们列出报价
客户答复：需要报价。
"""

print("="*60)
print("测试LLM品牌价格解析")
print("="*60)
print(f"\n输入文本:\n{test_text}\n")
print("-"*60)

try:
    # 使用LLM模式解析
    result = parse_brand_price_text(test_text.strip(), use_llm=True)
    
    print("\n✅ LLM解析成功！\n")
    
    # 显示LLM原始返回
    if result.get('llm_raw_response'):
        print("📋 LLM原始返回:")
        print("-"*60)
        print(result['llm_raw_response'][:500])  # 前500字符
        if len(result['llm_raw_response']) > 500:
            print(f"... (总长度: {len(result['llm_raw_response'])} 字符)")
        print("-"*60)
        print()
    
    # 显示摘要
    if result.get('summary'):
        print(f"📝 规则摘要: {result['summary']}\n")
    
    # 显示解析出的规则
    rules = result.get('rules', [])
    print(f"📊 解析出 {len(rules)} 条规则:\n")
    for i, rule in enumerate(rules, 1):
        print(f"{i}. [{rule.get('rule_type', 'brand_price')}] {rule.get('component_category', 'N/A')}")
        if rule.get('brand'):
            print(f"   品牌: {rule['brand']}")
        if rule.get('brand_note'):
            print(f"   备注: {rule['brand_note']}")
        if rule.get('model_spec'):
            print(f"   型号: {rule['model_spec']}")
        if rule.get('price_mode') and rule['price_mode'] != 'none':
            if rule['price_mode'] == 'multiplier':
                print(f"   价格: 面价×{rule.get('price_multiplier', 0)}")
            else:
                print(f"   价格: {rule['price_mode']}")
        print()
    
    print("="*60)
    print("✅ 测试完成！LLM调用正常工作")
    print("="*60)
    
except Exception as e:
    print(f"\n❌ LLM解析失败:")
    print(f"   错误: {e}")
    import traceback
    traceback.print_exc()
    print("="*60)
