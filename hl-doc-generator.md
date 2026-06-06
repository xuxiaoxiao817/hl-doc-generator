---
name: hl-doc-generator
description: 读取需求文档、UX設計、高保真/低保真原型等输入，结合 Spring Boot 项目现有代码结构和 MySQL 表结构，生成面向开发团队的概要设计文档 (.docx)，含模块设计、接口设计、完整 DDL 脚本。
type: skill
---

# 概要设计文档生成技能

## 触发条件

用户表达以下需求时触发：
- "生成概要设计文档" / "写概要设计"
- "出设计文档" / "根据需求出设计"
- 上传需求文档/原型/UX 并请求输出设计文档

## 用户需提供

1. **需求输入**（至少一项）：
   - PRD 文档（Markdown / Word / 文本）
   - UX 设计说明 / 高保真原型描述
   - 低保真线框图 / 原型截图
   - 会议纪要、用户故事等补充材料
2. **项目源码路径**（强烈建议）：当前 Spring Boot 项目的根路径，用于理解代码结构和现有表结构
3. **补充说明**（可选）：特殊约束、技术偏好、已有方案等

## 工作流程总览

```
用户提供：需求文档 + 设计稿 + 项目源码路径
        │
        ▼
┌─ Phase 0: 代码与表结构理解 ────────────────────────────┐
│  扫描项目结构、提取现有 DDL / Entity、分析代码模式       │
│  输出「代码上下文摘要」，确保新设计与现有体系一致         │
└─────────────────────────────────────────────────────────┘
        │
        ▼
┌─ Phase 1: 需求分析与模块划分 ───────────────────────────┐
│  理解需求输入，识别功能模块，划定微服务/模块边界          │
└─────────────────────────────────────────────────────────┘
        │
        ▼
┌─ Phase 2: 架构与接口设计 ───────────────────────────────┐
│  总体架构、技术选型、RESTful API、服务间调用             │
└─────────────────────────────────────────────────────────┘
        │
        ▼
┌─ Phase 3: 数据库设计 (含 DDL) ─────────────────────────┐
│  ER 关系、表结构、DDL 建表脚本 + 初始化数据 INSERT      │
└─────────────────────────────────────────────────────────┘
        │
        ▼
┌─ Phase 4: 生成 Word 文档 ───────────────────────────────┐
│  用 python-docx 生成排版规范的 .docx 设计文档            │
└─────────────────────────────────────────────────────────┘
```

---

## Phase 0：代码与表结构理解

**目标**：在动手设计之前，先充分理解现有代码的模式和数据库结构，确保新设计不跑偏。

### 0.1 扫描项目结构

```bash
# 查看顶层模块结构（Maven 多模块）
find <project_root> -name "pom.xml" -maxdepth 2

# 查看包结构
ls <project_root>/src/main/java/com/xxx/

# 查看分层模式（Controller / Service / Mapper / Entity）
find <project_root> -name "*Controller.java" -maxdepth 5 | head -10
find <project_root> -name "*Service.java" -maxdepth 5 | head -10
find <project_root> -name "*Mapper.java" -maxdepth 5 | head -10
find <project_root> -name "*Entity.java" -o -name "*.java" -path "*/entity/*" | head -10
```

### 0.2 理解现有数据库表结构

搜索项目中所有 SQL 脚本和 ORM 定义：

```bash
# 查找 DDL 脚本
find <project_root> -name "*.sql" -type f

# 查找 MyBatis XML
find <project_root> -name "*.xml" -path "*/mapper/*" | head -10

# 查找 Entity 类中的表注解
grep -rn "@Table\|@TableName\|@Entity" <project_root>/src/main/java/ --include="*.java" | head -30

# 查找字段注解
grep -rn "@Column\|@TableField" <project_root>/src/main/java/ --include="*.java" | head -30
```

### 0.3 提取代码模式与规范

分析结论记录到「代码上下文摘要」中，至少包含：

**表结构惯例（示例）**：
- 所有表是否有统一前缀
- 主键策略：自增 BIGINT / 雪花 ID / UUID
- 通用字段：`create_time`、`update_time`、`is_deleted` 等
- 字段命名风格：snake_case 还是 camelCase
- 字符集：utf8mb4 / utf8
- 引擎：InnoDB

**API 惯例（示例）**：
- 路径前缀：`/api/v1/xxx`
- 统一响应体：`R<T>` / `Result<T>` / `ApiResponse`
- 分页参数风格：page/size 或 pageNum/pageSize
- 异常处理：全局 `@RestControllerAdvice`

**代码分层惯例（示例）**：
- Controller → Service → Mapper 三层结构
- 是否使用 MyBatis-Plus / JPA / 原生 MyBatis
- 是否使用 DTO / VO / BO 等对象分层

### 0.4 输出「代码上下文摘要」

生成一份简短的结构摘要文本，新设计严格参照此摘要保持一致。摘要格式：

```json
{
  "project": "xxx-service",
  "db_conventions": {
    "engine": "InnoDB",
    "charset": "utf8mb4",
    "id_strategy": "BIGINT AUTO_INCREMENT",
    "common_fields": ["create_time", "update_time"],
    "naming": "snake_case",
    "table_prefix": null
  },
  "api_conventions": {
    "prefix": "/api/v1",
    "response_wrapper": "R<T>",
    "page_param": "pageNum/pageSize"
  },
  "orm": "MyBatis-Plus",
  "existing_relevant_tables": ["user", "order"],
  "risk_notes": []
}
```

**一致性检查规则**：Phase 1-4 中所有涉及接口命名、表设计、字段定义的产出，必须与此摘要保持一致。如果有意偏离，必须在文档中标注理由。

---

## Phase 1：需求分析与模块划分

### 1.1 读取需求输入

阅读用户提供的所有需求文档、UX 描述、原型设计等。关注以下信息：

- **功能性需求**：系统要做什么，核心功能点
- **用户角色**：谁在使用系统
- **业务流程**：核心业务如何流转
- **数据需求**：需要管理哪些核心数据实体
- **约束条件**：性能、安全、合规等

### 1.2 识别核心实体

从需求中提取名词，初步识别数据实体：

```
需求文本: "用户可以在平台上创建订单并支付"
→ 实体: 用户(User)、订单(Order)、支付记录(Payment)
```

### 1.3 模块/服务划分

参照 Phase 0 的现有项目结构，按业务域划分模块：

| 模块 | 职责 | 对应微服务 |
|------|------|-----------|
| 用户模块 | 注册、登录、权限 | user-service |
| 订单模块 | 创建订单、订单状态管理 | order-service |
| 支付模块 | 支付对接、退款 | payment-service |

### 1.4 补充分析

对不明确的需求进行标注：
- ⚠️ 信息不足 — 标注待确认
- 🔄 与现有功能重叠 — 标注可能复用

---

## Phase 2：架构与接口设计

### 2.1 总体架构

描述系统架构，包括：
- 微服务划分与职责
- 服务间通信方式（Feign / 消息队列）
- API 网关统一入口
- 注册中心与配置中心

### 2.2 技术栈选型表

| 层级 | 技术 | 说明 |
|------|------|------|
| 开发语言 | Java 17+ | Spring Boot 3.x |
| 数据库 | MySQL 5.7+ | 共享数据库（具体版本按项目实际） |
| ORM | MyBatis-Plus / JPA | 保持与现有项目一致（参照 Phase 0） |
| 服务调用 | Spring Cloud OpenFeign | |
| 消息队列 | RocketMQ / RabbitMQ | 按需要选择 |
| 缓存 | Redis | |
| 网关 | Spring Cloud Gateway | |

### 2.3 API 接口设计

每个接口列出：

| 方法 | 路径 | 说明 | 请求参数 | 响应 |
|------|------|------|---------|------|
| POST | /api/v1/order/create | 创建订单 | CreateOrderReq | R<OrderVO> |
| GET | /api/v1/order/{id} | 查询订单详情 | 路径参数 id | R<OrderVO> |
| POST | /api/v1/order/list | 分页查询订单 | PageReq | R<PageResult<OrderVO>> |

API 路径风格、响应体结构等**必须与 Phase 0 的「代码上下文摘要」保持一致**。

---

## Phase 3：数据库设计（含 DDL）

### 3.1 ER 关系描述

用文本描述核心实体之间的关系：

```
User (1) ──── (N) Order
Order (1) ──── (N) OrderItem
Order (1) ──── (1) Payment
```

### 3.2 表结构设计

每张表需包含完整字段定义。字段命名、类型选择、通用字段**必须与 Phase 0 的惯例一致**。

**表名规范**（共享数据库下）：
- 如果已有表没有前缀，新表沿用无前缀风格
- 如果已有表有前缀（如 `ord_order`），新表遵循相同前缀规则

**示例表设计**（假设 Phase 0 摘要显示现有惯例是 snake_case + BIGINT ID + create_time/update_time）：

**`order` 订单表**

| 字段名 | 类型 | 长度 | 是否为空 | 默认值 | 说明 |
|--------|------|------|---------|-------|------|
| id | bigint | - | NO | AUTO_INCREMENT | 主键 |
| order_no | varchar | 32 | NO | - | 订单号(UK) |
| user_id | bigint | - | NO | - | 用户ID |
| status | tinyint | 4 | NO | 0 | 0待支付 1已支付 2已发货 3已完成 4已关闭 |
| total_amount | decimal | 10,2 | NO | - | 订单金额 |
| remark | varchar | 500 | YES | NULL | 备注 |
| create_time | datetime | - | NO | CURRENT_TIMESTAMP | 创建时间 |
| update_time | datetime | - | NO | CURRENT_TIMESTAMP | 更新时间 |

### 3.3 DDL 脚本生成

DDL 脚本必须满足以下质量要求：
1. **兼容 MySQL 5.7 及以上版本**
2. **包含完整的字段注释**
3. **包含主键、唯一键、普通索引**
4. **统一使用 InnoDB + utf8mb4**
5. **创建时间/更新时间使用 DATETIME 类型**

```sql
-- 订单表
CREATE TABLE `order` (
  `id`           BIGINT          NOT NULL AUTO_INCREMENT COMMENT '主键',
  `order_no`     VARCHAR(32)     NOT NULL COMMENT '订单号',
  `user_id`      BIGINT          NOT NULL COMMENT '用户ID',
  `status`       TINYINT(4)      NOT NULL DEFAULT 0 COMMENT '状态: 0待支付 1已支付 2已发货 3已完成 4已关闭',
  `total_amount` DECIMAL(10,2)   NOT NULL COMMENT '订单金额',
  `remark`       VARCHAR(500)    DEFAULT NULL COMMENT '备注',
  `create_time`  DATETIME        NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
  `update_time`  DATETIME        NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
  PRIMARY KEY (`id`),
  UNIQUE KEY `uk_order_no` (`order_no`),
  KEY `idx_user_id` (`user_id`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='订单表';
```

### 3.4 初始化数据脚本

对于配置表、字典表等需要初始数据的表，输出 INSERT 脚本：

```sql
-- 订单状态字典表
CREATE TABLE `order_status_dict` (
  `id`     INT           NOT NULL AUTO_INCREMENT COMMENT '主键',
  `code`   TINYINT(4)    NOT NULL COMMENT '状态编码',
  `name`   VARCHAR(20)   NOT NULL COMMENT '状态名称',
  `sort`   INT           NOT NULL DEFAULT 0 COMMENT '排序',
  PRIMARY KEY (`id`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='订单状态字典';

-- 初始化数据
INSERT INTO `order_status_dict` (`code`, `name`, `sort`) VALUES
(0, '待支付', 1),
(1, '已支付', 2),
(2, '已发货', 3),
(3, '已完成', 4),
(4, '已关闭', 5);
```

### 3.5 一致性校验

DDL 产出后，对照 Phase 0 的「代码上下文摘要」进行检查：
- 字段命名风格是否一致
- 通用字段是否齐全（create_time / update_time）
- 主键策略是否一致
- 已有相关表的结构是否被合理复用而非重复创建

---

## Phase 4：生成 Word 文档

### 4.1 安装依赖

```bash
pip install python-docx --break-system-packages
```

### 4.2 文档结构

使用 python-docx 生成排版规范的 .docx 文件，文档结构如下：

```
封面
修订记录（表格）
目录占位

1. 项目概述
  1.1 项目背景
  1.2 项目目标
  1.3 适用范围
  1.4 术语表（表格）

2. 总体架构设计
  2.1 系统架构
  2.2 微服务划分
  2.3 技术栈选型（表格）

3. 模块详细设计
  3.1 模块A
  3.2 模块B
  ...

4. 接口设计
  4.1 RESTful API（表格）
  4.2 服务间调用
  4.3 消息队列

5. 数据库设计
  5.1 ER 关系
  5.2 表结构（每张表一个表格 + DDL 代码块）
  5.3 初始化数据（INSERT 脚本）
  5.4 索引策略

6. 业务流程设计
  6.1 核心流程1
  6.2 核心流程2

7. 非功能性设计
  7.1 性能要求
  7.2 安全设计
  7.3 监控告警

8. 部署架构
  8.1 部署拓扑
  8.2 环境划分

附录：代码上下文摘要（来自 Phase 0）
```

### 4.3 python-docx 生成要点

```python
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

doc = Document()

# 设置默认字体
style = doc.styles['Normal']
font = style.font
font.name = '微软雅黑'
font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# 封面
# 使用居中 + 大号字体 + 加粗显示标题

# 章节标题
# Heading 1 / Heading 2 / Heading 3

# 表格
# 表头用深色底纹 + 白色加粗字体
# 数据行用交替颜色

# 代码块
# 使用等宽字体 + 灰色底纹段落

# DDL 脚本
# 使用 Courier New / Consolas 字体，灰色背景
```

### 4.4 文档排版规范

| 元素 | 规范 |
|------|------|
| 标题层级 | Heading 1 → 2 → 3，逐级缩进 |
| 表格 | 表头加粗、深色底纹、内容居左 |
| DDL 代码 | 等宽字体（Consolas / Courier New），浅灰背景 |
| 关键术语 | 文档中首次出现时加粗 |
| 页眉 | 文档名称 + 版本 |
| 页脚 | 页码 |

---

## 边界情况处理

| 情况 | 处理方式 |
|------|---------|
| 未提供项目源码 | 跳过 Phase 0，在文档中标注"未分析现有代码，设计基于需求推断" |
| 找不到 DDL / Entity | 只分析能获取到的代码模式，标注"未找到数据库定义，表结构设计纯属新建" |
| 需求文档不完整 | 标注信息缺口，问号标注待确认项 |
| 现有代码与需求有冲突 | 在文档中单独一节说明冲突点及建议 |
| 设计稿与 PRD 描述不一致 | 以 PRD 为准，标注"与设计稿有差异" |
| 多个输入文件内容冲突 | 列出冲突点，给出推荐方案并说明理由 |
| 已有表与新设计表重复 | 标注"现有表 xxx 已覆盖此功能，建议复用" |

---

## 完整示例（用户视角）

**用户**：（上传 PRD.md + Figma 设计说明 + 项目源码路径）
"帮我出一份概要设计文档"

**AI 执行**：
1. Phase 0: 扫描项目 → 发现 MyBatis-Plus + snake_case DDL + 统一 `R<T>` 响应
2. Phase 1: 读取 PRD → 识别用户模块、订单模块、支付模块
3. Phase 2: 设计 API → 沿用 `/api/v1/xxx` + `R<T>`
4. Phase 3: 设计 DDL → 沿用现有 BIGINT ID + create_time/update_time 惯例，含初始化 INSERT
5. Phase 4: 生成 .docx → 排版规范的概要设计文档

**输出**：概要设计文档_v1.0.docx
