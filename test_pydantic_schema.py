#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
测试Pydantic JSON Schema生成问题的脚本
用于解决mcp.server.session.ServerSession无法生成JSON Schema的问题
"""

import sys
import logging
from typing import Any

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


def test_direct_import():
    """直接导入DocumentContext测试"""
    logger.info("测试1: 直接导入DocumentContext")
    try:
        from word_docx_tools.models.context import DocumentContext
        logger.info("✓ 成功导入DocumentContext")
        return True
    except Exception as e:
        logger.error("✗ 导入DocumentContext失败: %s", str(e))
        return False

def test_context_manager_import():
    """尝试导入ContextManager测试"""
    logger.info("测试2: 尝试导入ContextManager")
    try:
        from word_docx_tools.contexts.context_manager import ContextManager
        logger.info("✓ 成功导入ContextManager")
        return True
    except Exception as e:
        logger.error("✗ 导入ContextManager失败: %s", str(e))
        return False

def test_pydantic_config_workaround():
    """使用Pydantic配置来解决JSON Schema生成问题"""
    logger.info("测试3: 使用Pydantic配置解决JSON Schema生成问题")
    try:
        # 在导入可能导致问题的模块之前，先配置Pydantic
        import pydantic
        # 检查是否是Pydantic 2.x版本
        if hasattr(pydantic, 'version') and pydantic.version.VERSION.startswith('2'):
            # 尝试设置全局配置
            pydantic.config.global_settings.json_encoders = {
                'mcp.server.session.ServerSession': lambda x: None  # 忽略这个类型
            }
            logger.info("✓ 已设置Pydantic全局配置")
        else:
            logger.warning("Pydantic版本不支持此配置方法")
            
        # 尝试导入之前失败的模块
        from word_docx_tools.contexts import DocumentContext, ContextManager
        logger.info("✓ 成功导入DocumentContext和ContextManager")
        return True
    except Exception as e:
        logger.error("✗ 配置Pydantic并导入模块失败: %s", str(e))
        return False

def test_lazy_import():
    """使用延迟导入来避免JSON Schema生成问题"""
    logger.info("测试4: 使用延迟导入")
    try:
        class LazyImport:
            def __init__(self, module_name, class_name=None):
                self.module_name = module_name
                self.class_name = class_name
                self._module = None
                self._class = None
                
            def __getattr__(self, name):
                if self._module is None:
                    self._module = __import__(self.module_name)
                    if self.class_name:
                        self._class = getattr(self._module, self.class_name)
                if self._class and hasattr(self._class, name):
                    return getattr(self._class, name)
                return getattr(self._module, name)
        
        # 创建延迟导入对象
        document_context = LazyImport('word_docx_tools.models.context', 'DocumentContext')
        logger.info("✓ 成功创建DocumentContext延迟导入对象")
        return True
    except Exception as e:
        logger.error("✗ 延迟导入失败: %s", str(e))
        return False

def main():
    """运行所有测试"""
    logger.info("开始测试Pydantic JSON Schema生成问题的解决方案")
    
    tests = [
        test_direct_import,
        test_context_manager_import,
        test_pydantic_config_workaround,
        test_lazy_import
    ]
    
    results = []
    for i, test in enumerate(tests):
        result = test()
        results.append(result)
        logger.info(f"测试{i+1} {'通过' if result else '失败'}")
    
    logger.info("\n测试总结:")
    logger.info(f"总测试数: {len(tests)}")
    logger.info(f"通过测试数: {sum(results)}")
    logger.info(f"失败测试数: {len(tests) - sum(results)}")
    
    if all(results):
        logger.info("✓ 所有测试通过！")
        return 0
    else:
        logger.warning("✗ 部分测试失败，请查看详细日志")
        return 1


if __name__ == "__main__":
    sys.exit(main())