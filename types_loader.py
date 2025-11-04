"""类型定义加载模块"""
import json
from pathlib import Path
from typing import Dict, Any, Optional


class TypeInfo:
    """类型信息"""
    def __init__(self, type_name: str, display_name: str, is_list: bool):
        self.type_name = type_name
        self.display_name = display_name
        self.is_list = is_list


class TypesLoader:
    """加载并管理类型定义"""
    
    def __init__(self, types_path: Path):
        self.types_path = types_path
        self.types: Dict[str, TypeInfo] = {}
        self.load()
    
    def load(self) -> None:
        """从 Types.json 加载类型定义"""
        if not self.types_path.exists():
            return
        
        try:
            with self.types_path.open('r', encoding='utf-8') as f:
                data = json.load(f)
            
            for item in data:
                type_name = item.get("type")
                if type_name:
                    self.types[type_name] = TypeInfo(
                        type_name=type_name,
                        display_name=item.get("name", type_name),
                        is_list=bool(item.get("isList", False))
                    )
        except Exception as e:
            print(f"加载类型定义失败: {e}")
    
    def get_type_info(self, type_name: str) -> Optional[TypeInfo]:
        """获取类型信息"""
        return self.types.get(type_name)
    
    def is_list_type(self, type_name: str) -> bool:
        """判断是否为列表类型"""
        type_info = self.get_type_info(type_name)
        return type_info.is_list if type_info else type_name.endswith("List")

