# 千星奇域配置转换工具 MiliastraConfigTool

## 目标
- 使用EXCEL简化需要处理大量配置数据的情况
- 简化蓝图读取大量配置数据的方式

## 说明
- test/配置测试.gil为测试工程
- 工具使用AI编写，未经充分测试，后面有空慢慢测试
- 未测试游戏中大量数据情况下是否存在性能问题（节点图执行数、执行负载、字典相关性能等）

## 约定
- EXCEL表单行数据结构体必须存在整数ID字段
- EXCEL表数据结构为单行数据结构列表，字段名为“数据字典”

## 导出EXCEL流程
- 在千星沙箱中导出单行数据结构体json，导出表数据结构体json，存入define目录，在Structs.json中添加一项配置如下：
```
    {
        "structId" : "1077936129",
        "structMapId" : "1077936130",
        "structName" : "Test1配置",
        "structMapName" : "Test1配置字典"
    }
```
- 导出数据json，打开工具选择EXCEL->json，选择该数据json，点击导出excel

## 导入EXCEL流程
- 修改EXCEL数值后，打开工具选择json->EXCEL，选择excel导出json
- 在千星沙箱中数据编辑中，选择导入变量，选择上一步导出的json

