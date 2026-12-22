# -*- coding: utf-8 -*-
"""
config_loader.py —— 静态配置 JSON 统一加载器（带进程内缓存）

所有静态字典、科目路径表、指标口径表、选股器字段与预设都放在 config/*.json，
由各业务模块启动时加载，避免在 .py 源码中硬编码大段字典。
"""
import json
import os
from functools import lru_cache

CONFIG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config")


@lru_cache(maxsize=64)
def load_config(name):
    """按文件名（可省略 .json 后缀）读取 config/ 下的 JSON 配置。"""
    fname = name if name.endswith(".json") else f"{name}.json"
    path = os.path.join(CONFIG_DIR, fname)
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def config_path(name):
    """返回 config/ 下配置文件的绝对路径。"""
    fname = name if name.endswith(".json") else f"{name}.json"
    return os.path.join(CONFIG_DIR, fname)
