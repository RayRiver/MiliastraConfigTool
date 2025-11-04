"""结构体定义加载模块"""
import json
from pathlib import Path
from typing import List, Optional, Any, Dict


class FieldDef:
    """字段定义"""
    def __init__(self, key: str, param_type: str, default_value: Any = None):
        self.key = key
        self.param_type = param_type
        self.default_value = default_value


class StructDef:
    """结构体定义"""
    def __init__(self, name: str, struct_id: Optional[str] = None):
        self.name = name
        self.struct_id = struct_id
        self.fields: List[FieldDef] = []
    
    def add_field(self, field: FieldDef) -> None:
        """添加字段"""
        self.fields.append(field)


class StructMapping:
    """结构体映射信息"""
    def __init__(self, struct_id: str, struct_name: str, struct_map_id: Optional[str] = None, 
                 struct_map_name: Optional[str] = None):
        self.struct_id = struct_id
        self.struct_name = struct_name
        self.struct_map_id = struct_map_id
        self.struct_map_name = struct_map_name


class StructLoader:
    """加载结构体定义"""
    
    def __init__(self, define_dir: Path):
        self.define_dir = define_dir
        self.mappings: Dict[str, StructMapping] = {}
        self._load_mappings()
    
    def _load_mappings(self) -> None:
        """加载 Structs.json 中的映射信息"""
        structs_file = self.define_dir / "Structs.json"
        if not structs_file.exists():
            return
        
        try:
            with structs_file.open('r', encoding='utf-8') as f:
                data = json.load(f)
            
            for item in data:
                struct_id = item.get("structId")
                if struct_id:
                    self.mappings[struct_id] = StructMapping(
                        struct_id=struct_id,
                        struct_name=item.get("structName", ""),
                        struct_map_id=item.get("structMapId"),
                        struct_map_name=item.get("structMapName")
                    )
        except Exception as e:
            print(f"加载 Structs.json 失败: {e}")
    
    def find_template_by_struct_id(self, struct_id: str) -> Optional[Path]:
        """根据 structId 查找对应的模板文件"""
        mapping = self.mappings.get(struct_id)
        if not mapping or not mapping.struct_name:
            return None
        
        # 在 define 目录查找对应名称的 JSON 文件
        template_path = self.define_dir / f"{mapping.struct_name}.json"
        if template_path.exists():
            return template_path
        
        return None
    
    def extract_struct_id_from_data(self, data_json_path: Path) -> Optional[str]:
        """从数据 JSON 中提取 value_structId"""
        try:
            with data_json_path.open('r', encoding='utf-8') as f:
                data = json.load(f)
            
            # 递归查找 value_structId
            def _find_struct_id(obj: Any) -> Optional[str]:
                if isinstance(obj, dict):
                    # 直接找到 value_structId
                    if "value_structId" in obj:
                        return obj["value_structId"]
                    
                    # 递归查找
                    for value in obj.values():
                        result = _find_struct_id(value)
                        if result:
                            return result
                
                elif isinstance(obj, list):
                    for item in obj:
                        result = _find_struct_id(item)
                        if result:
                            return result
                
                return None
            
            return _find_struct_id(data)
        
        except Exception as e:
            print(f"提取 structId 失败: {e}")
            return None
    
    @staticmethod
    def load_from_template(template_path: Path) -> StructDef:
        """从模板 JSON 加载结构体定义
        
        支持两种格式：
        1. 非字典格式（如 Test1配置.json）：定义单行结构
        2. 字典格式（如 Test1配置字典.json）：定义整表结构
        """
        if not template_path.exists():
            raise FileNotFoundError(f"模板文件不存在: {template_path}")
        
        with template_path.open('r', encoding='utf-8') as f:
            data = json.load(f)
        
        name = data.get("name", template_path.stem)
        struct_def = StructDef(name=name)
        
        # 尝试解析字段列表
        fields_data = data.get("value", [])
        
        for item in fields_data:
            key = item.get("key")
            param_type = item.get("param_type")
            
            if not key or not param_type:
                continue
            
            # 获取默认值
            default_value = None
            if "value" in item:
                val_obj = item["value"]
                if isinstance(val_obj, dict):
                    default_value = val_obj.get("value")
            
            struct_def.add_field(FieldDef(key, param_type, default_value))
        
        return struct_def
    
    @staticmethod
    def is_dict_template(template_path: Path) -> bool:
        """判断模板是否为字典类型（定义整表）"""
        try:
            with template_path.open('r', encoding='utf-8') as f:
                data = json.load(f)
            
            # 递归查找 Dict 类型
            def _contains_dict(obj: Any) -> bool:
                if isinstance(obj, dict):
                    if obj.get("type") == "Dict" or obj.get("param_type") == "Dict":
                        return True
                    return any(_contains_dict(v) for v in obj.values())
                elif isinstance(obj, list):
                    return any(_contains_dict(item) for item in obj)
                return False
            
            return _contains_dict(data)
        except Exception:
            return False

