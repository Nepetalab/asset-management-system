# 企业资产管理系统（Asset Management System）

## （一）项目简介

这是一个基于 Node.js + Express + SQLite 开发的企业资产管理系统，用于管理公司固定资产（如电脑、显示器、办公桌椅等）。 本系统实现了资产的增删改查功能、分页查询、模糊搜索、条件筛选、数据看板统计、Excel 导出、种子数据初始化以及核心接口测试。

------------------------------------------------------------------------

## （二）技术栈

-   后端：Node.js + Express
-   数据库：SQLite
-   数据处理：SQL
-   数据导出：xlsx
-   测试：Jest + Supertest
-   前端展示：HTML + ECharts

------------------------------------------------------------------------

## （三）项目功能

### 1. 资产管理（CRUD）

-   新增资产
-   查询资产
-   编辑资产
-   删除资产

### 2. 查询功能

-   分页
-   按资产名称模糊搜索
-   按资产类别筛选
-   按资产状态筛选
-   按 id 倒序排序

### 3. 数据看板（index.html）

-   资产总数统计、总资产价值统计
-   按类别统计（饼图）
-   近月新增资产趋势统计（折线图）

### 4. Excel 导出

-   支持将当前筛选结果从浏览器‘<http://localhost:3000/assets/export’导出为> Excel 文件（assets_export.xlsx）

### 5. 种子数据初始化

-   项目首次启动时自动初始化 30 条资产种子数据
-   覆盖电子设备、办公家具、其他等类别
-   覆盖在用、闲置、维修、报废等状态

### 6. 核心接口测试（～/test/app.test.js）

-   使用 Jest + Supertest 对核心接口进行测试

------------------------------------------------------------------------

## （五）项目启动方式

-   1.安装依赖：npm install
-   2.启动方式：node server.js
-   3.启动后访问：<http://localhost:3000>
-   4.看板功能访问：index.html
-   5.导出访问：<http://localhost:3000/assets/export>
-   6.测试运行方式：npm test （显示PASS test/app.test.js）

------------------------------------------------------------------------

## （六）核心接口说明

1.  资产管理接口

-   get/assets：查询资产列表
-   post/assets：新增资产
-   put/assets/:id：编辑资产
-   delete/assets/:id：软删除资产

2.  查询参数示例

-   get/assets?page=1&pageSize=10&name=Mac&category=电子设备&status=在用

3.数据看板接口

-   get/stats/summary：总数与总价值
-   get/stats/status：按状态统计
-   get/stats/category：按类别统计
-   get/stats/trend：按月份统计趋势

4.导出接口

-   get/assets/export：导出当前筛选结果为 Excel
