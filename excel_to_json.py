"""Excel 转 JSON 转换器"""
import json
from pathlib import Path
from typing import List, Dict, Any, Optional

from openpyxl import load_workbook

from struct_loader import StructDef
from types_loader import TypesLoader


class ExcelToJsonConverter:
    """Excel 转 JSON 转换器"""
    
    def __init__(self, struct_def: StructDef, types_loader: Optional[TypesLoader] = None):
        self.struct_def = struct_def
        self.types_loader = types_loader
    
    def convert(self, excel_path: Path, json_path: Path, struct_id: str = None) -> None:
        """执行转换
        
        Args:
            excel_path: Excel 文件路径
            json_path: 输出 JSON 文件路径
            struct_id: 结构体 ID（可选，如果不提供则从 Excel 读取）
        """
        # 读取 Excel
        wb = load_workbook(excel_path)
        ws = wb.active
        
        # 从第一行读取 structId 和 structMapId
        struct_info = self._read_struct_info(ws)
        
        # 如果没有传入 struct_id，使用从 Excel 读取的
        if struct_id is None:
            struct_id = struct_info.get("structId", "1077936129")
        
        struct_map_id = struct_info.get("structMapId", "1077936130")
        
        # 读取表头
        headers = self._read_headers(ws)
        
        # 读取数据行
        rows = self._read_rows(ws, headers)
        
        # 构建 JSON 结构
        json_data = self._build_json_structure(rows, struct_id, struct_map_id)
        
        # 保存 JSON
        with json_path.open('w', encoding='utf-8') as f:
            json.dump(json_data, f, ensure_ascii=False, indent=3)
    
    def _read_struct_info(self, ws) -> Dict[str, str]:
        """从第0行（第1行）前两列读取 structId 和 structMapId"""
        struct_info = {
            "structId": "",
            "structMapId": ""
        }
        
        try:
            # 第0行第一列：structId
            cell1 = ws.cell(row=1, column=1).value
            if cell1:
                struct_info["structId"] = str(cell1)
            
            # 第0行第二列：structMapId
            cell2 = ws.cell(row=1, column=2).value
            if cell2:
                struct_info["structMapId"] = str(cell2)
        except Exception:
            pass
        
        return struct_info
    
    def _read_headers(self, ws) -> List[str]:
        """读取表头（第1行为字段名，第2行为类型名）- 第0行是struct IDs"""
        second_row = next(ws.iter_rows(min_row=2, max_row=2, values_only=True))
        return [str(cell) if cell is not None else "" for cell in second_row]
    
    def _read_rows(self, ws, headers: List[str]) -> List[Dict[str, Any]]:
        """读取数据行（从第4行开始，因为第0行是IDs，第1行是字段名，第2行是类型名）"""
        rows = []
        
        for row_cells in ws.iter_rows(min_row=4, values_only=True):
            if not row_cells or all(cell is None or cell == "" for cell in row_cells):
                continue  # 跳过空行
            
            row_dict = {}
            for i, cell_value in enumerate(row_cells):
                if i < len(headers):
                    header = headers[i]
                    row_dict[header] = cell_value
            
            rows.append(row_dict)
        
        return rows
    
    def _build_json_structure(self, rows: List[Dict[str, Any]], struct_id: str, struct_map_id: str) -> Dict[str, Any]:
        """构建 JSON 数据结构"""
        dict_entries = []
        
        for row in rows:
            # 构建字段值列表
            field_values = []
            row_id = None
            
            for field in self.struct_def.fields:
                # 根据字段类型或中文名查找列值
                cell_value = self._find_field_value(row, field)
                
                # 如果是第一个字段（ID），保存
                if field == self.struct_def.fields[0]:
                    row_id = str(cell_value) if cell_value is not None else "0"
                
                # 转换为 JSON 格式
                json_value = self._convert_value(cell_value, field.param_type)
                
                field_values.append({
                    "param_type": field.param_type,
                    "value": json_value
                })
            
            # Dict 的 key 使用 row_id
            # 第一个字段的值也使用 row_id（保持一致）
            # 注意：从 Excel 导入时，ID 列的值会同时写入 Dict key 和第一个字段
            dict_entries.append({
                "key": {
                    "param_type": "Int32",
                    "value": row_id if row_id else "0"
                },
                "value": {
                    "param_type": "Struct",
                    "value": {
                        "structId": struct_id,
                        "type": "Struct",
                        "value": field_values
                    }
                }
            })
        
        # 构建完整的 JSON 结构（使用从 Excel 读取的 structMapId）
        return {
            "structId": struct_map_id,
            "type": "Struct",
            "value": [
                {
                    "param_type": "Dict",
                    "value": {
                        "type": "Dict",
                        "key_type": "Int32",
                        "value_type": "Struct",
                        "value": dict_entries,
                        "value_structId": struct_id
                    }
                }
            ]
        }
    
    def _find_field_value(self, row: Dict[str, Any], field) -> Any:
        """查找字段对应的单元格值
        
        优先使用字段的 key，如果找不到则尝试使用类型的中文名
        """
        # 先用字段名查找
        if field.key in row:
            return row[field.key]
        
        # 尝试用类型的中文名查找
        if self.types_loader:
            type_info = self.types_loader.get_type_info(field.param_type)
            if type_info and type_info.display_name in row:
                return row[type_info.display_name]
        
        # 返回默认值
        return None
    
    def _convert_value(self, cell_value: Any, param_type: str) -> Any:
        """将单元格值转换为 JSON 格式的值"""
        # 处理空值
        if cell_value is None or cell_value == "":
            # 列表类型返回空列表
            if self._is_list_type(param_type):
                return []
            # 其他类型返回默认值
            return self._get_default_value(param_type)
        
        # 处理列表类型
        if self._is_list_type(param_type):
            if isinstance(cell_value, str):
                # 三维向量列表用分号分隔，其他列表用逗号分隔
                if param_type == "Vector3List":
                    values = [v.strip() for v in str(cell_value).split(';') if v.strip()]
                else:
                    values = [v.strip() for v in str(cell_value).split(',') if v.strip()]
                return self._format_list_values(values, param_type)
            elif isinstance(cell_value, list):
                return self._format_list_values(cell_value, param_type)
            else:
                return [str(cell_value)]
        
        # 处理单值类型
        return self._format_single_value(cell_value, param_type)
    
    def _is_list_type(self, param_type: str) -> bool:
        """判断是否为列表类型"""
        if self.types_loader:
            return self.types_loader.is_list_type(param_type)
        return param_type.endswith("List")
    
    def _format_list_values(self, values: List[Any], param_type: str) -> List[str]:
        """格式化列表值"""
        base_type = param_type.replace("List", "") if param_type.endswith("List") else param_type
        
        formatted = []
        for v in values:
            formatted.append(self._format_single_value(v, base_type))
        
        return formatted
    
    def _format_single_value(self, value: Any, param_type: str) -> str:
        """格式化单个值"""
        if param_type == "Float" or param_type.startswith("Float"):
            try:
                return f"{float(value):.2f}"
            except:
                return "0.00"
        
        elif param_type == "Bool" or param_type.startswith("Bool"):
            if isinstance(value, bool):
                return "True" if value else "False"
            return "True" if str(value).lower() in ("true", "1", "yes") else "False"
        
        else:
            return str(value)
    
    def _get_default_value(self, param_type: str) -> str:
        """获取类型的默认值"""
        if param_type.startswith("Int") or param_type in ["Guid", "ConfigReference", "EntityReference", "Army"]:
            return "0"
        elif param_type == "Float":
            return "0.00"
        elif param_type == "Bool":
            return "False"
        elif param_type == "Vector3":
            return "0,0,0"
        else:
            return "0"

