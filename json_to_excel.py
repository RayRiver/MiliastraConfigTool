"""JSON 转 Excel 转换器"""
import json
from pathlib import Path
from typing import List, Dict, Any, Optional

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

from struct_loader import StructDef
from types_loader import TypesLoader


class JsonToExcelConverter:
    """JSON 转 Excel 转换器"""
    
    def __init__(self, struct_def: StructDef, types_loader: Optional[TypesLoader] = None):
        self.struct_def = struct_def
        self.types_loader = types_loader
    
    def convert(self, json_path: Path, excel_path: Path) -> None:
        """执行转换"""
        # 读取 JSON 数据
        with json_path.open('r', encoding='utf-8') as f:
            data = json.load(f)
        
        # 提取 structId 和 structMapId
        struct_info = self._extract_struct_info(data)
        
        # 提取数据行
        rows = self._extract_rows(data)
        
        # 创建 Excel
        wb = Workbook()
        ws = wb.active
        ws.title = self.struct_def.name[:31] if self.struct_def.name else "Sheet1"
        
        # 写入表头（包含 struct IDs）
        self._write_header(ws, struct_info)
        
        # 写入数据行
        for row_data in rows:
            self._write_row(ws, row_data)
        
        # 调整列宽
        self._adjust_column_width(ws)
        
        # 保存
        wb.save(excel_path)
    
    def _extract_struct_info(self, data: Dict[str, Any]) -> Dict[str, str]:
        """提取 structId 和 value_structId"""
        struct_info = {
            "structMapId": data.get("structId", ""),
            "structId": ""
        }
        
        # 递归查找 value_structId
        def _find_value_struct_id(obj: Any) -> Optional[str]:
            if isinstance(obj, dict):
                if "value_structId" in obj:
                    return obj["value_structId"]
                for value in obj.values():
                    result = _find_value_struct_id(value)
                    if result:
                        return result
            elif isinstance(obj, list):
                for item in obj:
                    result = _find_value_struct_id(item)
                    if result:
                        return result
            return None
        
        struct_info["structId"] = _find_value_struct_id(data) or ""
        return struct_info
    
    def _extract_rows(self, data: Dict[str, Any]) -> List[Dict[str, Any]]:
        """从 JSON 数据中提取行数据"""
        rows = []
        
        # 查找 Dict 结构
        dict_entries = self._find_dict_entries(data)
        
        for entry in dict_entries:
            # 提取 Dict 的 key
            key_obj = entry.get("key", {})
            dict_key = self._extract_value(key_obj)
            
            # 提取 value（Struct 数据）
            value_obj = entry.get("value", {})
            field_values = self._extract_struct_fields(value_obj)
            
            # 获取第一个字段（ID字段）的值
            id_value = None
            if field_values and len(field_values) > 0:
                id_value = self._extract_value(field_values[0])
            
            # 如果字段ID为0或无效，使用Dict的key
            final_id = dict_key
            if id_value and str(id_value) not in ["0", "", "None"]:
                final_id = id_value
            
            rows.append({
                "dict_key": dict_key,
                "field_id": id_value,
                "final_id": final_id,
                "fields": field_values
            })
        
        return rows
    
    def _find_dict_entries(self, obj: Any) -> List[Dict[str, Any]]:
        """递归查找 Dict 类型的 entries"""
        if isinstance(obj, dict):
            # 找到 Dict 类型
            if obj.get("type") == "Dict" and "value" in obj:
                entries = obj["value"]
                if isinstance(entries, list):
                    return entries
            
            # 递归查找
            for value in obj.values():
                result = self._find_dict_entries(value)
                if result:
                    return result
        
        elif isinstance(obj, list):
            for item in obj:
                result = self._find_dict_entries(item)
                if result:
                    return result
        
        return []
    
    def _extract_struct_fields(self, value_obj: Dict[str, Any]) -> List[Any]:
        """提取 Struct 的字段值列表"""
        if value_obj.get("param_type") == "Struct":
            struct_data = value_obj.get("value", {})
            if isinstance(struct_data, dict):
                return struct_data.get("value", [])
        return []
    
    def _extract_value(self, value_obj: Any) -> Any:
        """提取值对象中的实际值"""
        if isinstance(value_obj, dict):
            return value_obj.get("value")
        return value_obj
    
    def _write_header(self, ws, struct_info: Dict[str, str]) -> None:
        """写入表头（第0行：struct IDs，第1行：字段名，第2行：类型名）"""
        # 第0行（插入）：存储 structId 和 structMapId
        struct_row = [struct_info.get("structId", ""), struct_info.get("structMapId", "")]
        ws.append(struct_row)
        
        # 第1行：字段 key
        field_names = []
        for field in self.struct_def.fields:
            field_names.append(field.key)
        ws.append(field_names)
        
        # 第2行：类型名称（中文）
        type_names = []
        for field in self.struct_def.fields:
            if self.types_loader:
                type_info = self.types_loader.get_type_info(field.param_type)
                type_name = type_info.display_name if type_info else field.param_type
            else:
                type_name = field.param_type
            type_names.append(type_name)
        ws.append(type_names)
        
        # 设置表头样式
        # 第0行：浅灰色背景（结构信息）
        for cell in ws[1]:
            cell.font = Font(bold=True, size=9)
            cell.fill = PatternFill(start_color="F0F0F0", end_color="F0F0F0", fill_type="solid")
            cell.alignment = Alignment(horizontal="left", vertical="center")
        
        # 第1行（第2行）：橙色背景（字段名）
        for cell in ws[2]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # 第2行（第3行）：灰色背景（类型名）
        for cell in ws[3]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
    
    def _write_row(self, ws, row_data: Dict[str, Any]) -> None:
        """写入数据行"""
        row = []
        field_values = row_data["fields"]
        final_id = row_data.get("final_id")
        
        for i, field in enumerate(self.struct_def.fields):
            # 获取对应字段的值
            if i < len(field_values):
                field_obj = field_values[i]
                value = self._extract_value(field_obj)
                
                # 如果是第一个字段（ID），使用 final_id
                if i == 0:
                    value = final_id
                
                # 处理列表类型
                if isinstance(value, list):
                    # 三维向量列表使用分号分隔，其他列表使用逗号分隔
                    if field.param_type == "Vector3List":
                        value = ";".join(str(v) for v in value)
                    else:
                        value = ",".join(str(v) for v in value)
                
                row.append(value)
            else:
                row.append("")
        
        ws.append(row)
        
        # 设置单元格对齐（不换行）
        for cell in ws[ws.max_row]:
            cell.alignment = Alignment(vertical="center", wrap_text=False)
    
    def _adjust_column_width(self, ws) -> None:
        """根据内容自动调整列宽"""
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            
            for cell in column:
                try:
                    if cell.value:
                        # 计算实际显示长度（中文字符算2个宽度）
                        cell_str = str(cell.value)
                        cell_length = sum(2 if ord(c) > 127 else 1 for c in cell_str)
                        if cell_length > max_length:
                            max_length = cell_length
                except:
                    pass
            
            # 设置列宽，最小8，最大60
            adjusted_width = min(max(max_length + 2, 8), 60)
            ws.column_dimensions[column_letter].width = adjusted_width

