# 飞书 + DeepSeek 仓管智能体设计文档

## 1. 背景

当前系统本质上是一个基于 Flask + Excel 的设备管理平台，核心入口仍然是网页表单，业务动作集中在后端接口中，包括借用、审批、发货、归还、入库、维修和维修完成等流程。现有实现已经证明业务规则本身可行，但交互方式仍然偏传统管理系统，距离“智能体”还有明显差距：

- 用户必须打开网页并手动选择设备、填写表单。
- 系统无法直接理解自然语言需求。
- 飞书目前主要承担通知和审批卡片，尚未成为业务主入口。
- Excel 不适合作为高频、多轮会话、可审计的正式数据源。

本设计的目标是把系统演进成“飞书内的设备管理智能体”：用户通过飞书自然语言完成查询、借用、归还等动作，管理员通过飞书卡片完成审批、发货、入库、维修等确认，网页退居后台管理和兜底处理角色。

## 2. 设计目标

### 2.1 目标

一期系统必须同时满足以下目标：

1. 飞书成为主入口，网页不再是普通用户主要操作面。
2. 借用、审批、发货、归还、入库、维修全流程都能在飞书中完成。
3. DeepSeek 负责中文自然语言理解、意图识别、槽位提取和追问。
4. PostgreSQL 成为唯一事实数据源，彻底替代 Excel 的核心存储职责。
5. 写操作遵循“平衡型权限”：
   - 查询自动答复。
   - 借用和归还可以在用户确认后自动执行。
   - 发货、入库、维修、维修完成必须由管理员或具备对应权限的角色确认。
6. 所有关键动作可审计、可追溯、可幂等。

### 2.2 非目标

一期明确不包含以下内容：

1. 语音输入与语音回复。
2. OCR 自动识别设备标签或照片内容。
3. 多模型调度与复杂路由策略。
4. 多服务拆分、消息队列集群化、工作流引擎平台化。
5. 普通用户直接绕过确认或审批发起高风险写操作。
6. 将系统重写为 Java 服务。

## 3. 关键决策

### 3.1 技术栈决策

- 服务端语言：Python
- Web/API 框架：FastAPI
- 数据库：PostgreSQL
- ORM：SQLAlchemy 2.x
- 迁移工具：Alembic
- 定时任务：APScheduler
- 模型：DeepSeek
- 飞书集成：Bot 消息、卡片发送、卡片回调
- 文件存储：一期保留本地文件系统，后续可切换对象存储

### 3.2 为什么不使用 Java

本系统的首要瓶颈不在语言运行时，而在模型推理、飞书往返、数据库访问和业务规则复杂度。现有系统已在 Python 中具备业务原型，继续使用 Python 可以：

1. 最快复用现有业务逻辑。
2. 最快完成 Excel 到数据库迁移。
3. 最快接入 DeepSeek 与飞书。
4. 降低一期重写风险。

若未来出现高并发、跨团队协作、平台化扩展需求，再评估是否拆分出独立 Java 服务，而不是在一期为潜在性能收益重写全栈。

### 3.3 为什么不继续使用 Excel

Excel 适合作为早期原型数据源，不适合作为智能体系统的正式存储：

1. 并发写入脆弱，容易产生文件锁问题。
2. 难以支撑复杂状态流转和多轮对话审计。
3. 难以表达主单、明细、附件、提醒任务、会话上下文等结构。
4. 不利于权限控制、查询优化和后续报表分析。

因此，一期必须迁移到 PostgreSQL，并将 Excel 降级为可选导入导出格式。

## 4. 总体架构

系统采用单服务分层架构，避免一期过度工程化，同时确保职责清晰。

### 4.1 架构分层

1. 飞书接入层
   - 接收飞书消息事件。
   - 接收卡片按钮回调。
   - 发送文本消息、确认卡片、审批卡片、提醒卡片。
2. Agent 编排层
   - 调用 DeepSeek 完成意图识别、槽位提取和缺失字段追问。
   - 维护会话上下文。
   - 决定调用哪个业务工具。
3. 业务工具层
   - 提供结构化、幂等、可测试的业务操作接口。
   - 所有写操作都通过此层执行。
4. 规则引擎层
   - 校验设备状态、时间冲突、权限边界、流程门禁。
   - 决定动作是否需要用户确认或管理员确认。
5. 数据访问层
   - 负责 PostgreSQL 的读写与事务控制。
6. 网页后台层
   - 面向管理员，提供设备总览、异常处理、审计查询和兜底操作。

### 4.2 核心交互链路

统一链路为：

`飞书消息 -> 会话加载 -> DeepSeek 解析 -> 工具选择 -> 规则校验 -> 数据库事务 -> 飞书反馈`

这里有一个严格原则：

- DeepSeek 不直接写数据库。
- DeepSeek 不直接拼接 SQL。
- DeepSeek 不绕过审批规则。
- DeepSeek 的职责是“理解”和“编排”，不是“执行业务事实变更”。

## 5. 角色与权限模型

### 5.1 角色

系统至少支持以下角色：

- `user`：普通借用用户
- `admin`：系统管理员
- `warehouse_admin`：仓管/发货/入库管理员
- `repair_admin`：维修管理员

### 5.2 权限策略

按本项目已确认的平衡型权限执行：

1. 查询类操作
   - 自动答复，无需确认。
2. 借用类操作
   - 用户先通过自然语言发起。
   - 系统补全字段后生成确认卡片。
   - 用户确认后生成正式借用申请。
   - 管理员审批通过后才可发货。
3. 归还类操作
   - 用户发起自然语言归还。
   - 系统定位借单并给用户确认卡片。
   - 用户确认后登记为“已归还待入库”。
4. 发货、入库、维修、维修完成
   - 必须由管理员或对应角色确认执行。

## 6. 业务状态设计

### 6.1 设备状态

设备状态统一为：

- `IN_STOCK`：在库
- `RESERVED`：已预约
- `READY_TO_SHIP`：待发货
- `BORROWED`：借出
- `RETURNED_PENDING_WAREHOUSE`：已归还待入库
- `IN_MAINTENANCE`：维修中
- `DISABLED`：停用

### 6.2 借用单状态

- `DRAFT`：草稿
- `PENDING_USER_CONFIRM`：待用户确认
- `PENDING_APPROVAL`：待审批
- `APPROVED_PENDING_SHIP`：已审批待发货
- `SHIPPED`：已发货
- `PARTIALLY_RETURNED`：部分归还
- `RETURNED`：已归还
- `WAREHOUSED`：已入库
- `REJECTED`：已拒绝
- `CANCELLED`：已取消

### 6.3 借用单明细状态

- `PENDING_APPROVAL`
- `APPROVED_PENDING_SHIP`
- `SHIPPED`
- `RETURNED_PENDING_WAREHOUSE`
- `WAREHOUSED`
- `CANCELLED`

### 6.4 维修单状态

- `PENDING_CONFIRM`
- `IN_PROGRESS`
- `COMPLETED`
- `CANCELLED`

## 7. 数据库设计

核心设计原则是“主单 + 明细 + 审计 + 会话”。

### 7.1 用户与身份

#### `users`

- `id`
- `name`
- `phone`
- `department`
- `role`
- `status`
- `created_at`
- `updated_at`

#### `feishu_accounts`

- `id`
- `user_id`
- `feishu_open_id`
- `feishu_user_id`
- `feishu_union_id`
- `chat_id`
- `display_name`
- `created_at`
- `updated_at`

### 7.2 设备主数据

#### `device_categories`

- `id`
- `name`
- `code`
- `sort_order`

#### `devices`

- `id`
- `category_id`
- `asset_code`
- `name`
- `serial_no`
- `spec`
- `status`
- `location`
- `is_active`
- `remarks`
- `created_at`
- `updated_at`

#### `device_aliases`

- `id`
- `device_id`
- `alias`
- `source`
- `created_at`

`device_aliases` 用于支持自然语言下的设备别名和简称匹配，例如 “9010L”“9010”“那台莱森测试的相机”。

### 7.3 借用业务

#### `borrow_orders`

- `id`
- `request_no`
- `requester_user_id`
- `requester_name_snapshot`
- `customer_name`
- `purpose`
- `borrow_start_at`
- `borrow_end_at`
- `status`
- `source`
- `confirmed_at`
- `approved_at`
- `approved_by`
- `rejected_at`
- `rejected_by`
- `reject_reason`
- `cancelled_at`
- `created_at`
- `updated_at`

#### `borrow_order_items`

- `id`
- `order_id`
- `device_id`
- `device_name_snapshot`
- `item_status`
- `expected_return_at`
- `actual_return_at`
- `shipped_at`
- `shipped_by`
- `returned_at`
- `returned_by`
- `warehouse_at`
- `warehoused_by`
- `notes`
- `created_at`
- `updated_at`

采用主单和明细的原因：

1. 一个借用请求可能包含多台设备。
2. 多台设备可能存在分批归还和分批入库。
3. 单据和设备的生命周期不能简单地压平成一张表。

### 7.4 维修业务

#### `maintenance_orders`

- `id`
- `maintenance_no`
- `device_id`
- `device_name_snapshot`
- `reported_by`
- `reason`
- `estimated_repair_time`
- `status`
- `started_at`
- `completed_at`
- `completed_by`
- `result_summary`
- `created_at`
- `updated_at`

### 7.5 附件

#### `attachments`

- `id`
- `biz_type`
- `biz_id`
- `file_name`
- `file_path`
- `mime_type`
- `uploaded_by`
- `created_at`

### 7.6 审计与对话

#### `operation_logs`

- `id`
- `operator_user_id`
- `operator_name_snapshot`
- `channel`
- `action_type`
- `target_type`
- `target_id`
- `before_data`
- `after_data`
- `result`
- `created_at`

#### `agent_sessions`

- `id`
- `feishu_chat_id`
- `feishu_open_id`
- `current_intent`
- `session_status`
- `context_json`
- `last_active_at`
- `created_at`
- `updated_at`

#### `agent_turn_logs`

- `id`
- `session_id`
- `role`
- `raw_message`
- `parsed_intent`
- `tool_name`
- `tool_args`
- `tool_result`
- `model_name`
- `created_at`

### 7.7 定时任务

#### `scheduled_jobs`

- `id`
- `job_type`
- `biz_type`
- `biz_id`
- `run_at`
- `status`
- `payload_json`
- `last_error`
- `created_at`
- `updated_at`

## 8. DeepSeek 使用设计

### 8.1 模型职责

DeepSeek 只负责以下事情：

1. 意图识别
2. 参数提取
3. 缺失字段追问
4. 输出结构化结果

DeepSeek 不负责：

1. 直接写数据库
2. 直接判断高风险动作可否绕过审批
3. 自由生成不受约束的业务执行结果

### 8.2 推荐调用模式

优先采用结构化输出或工具调用模式，避免依赖自然语言字符串二次解析。模型应输出明确结构，例如：

```json
{
  "intent": "borrow_request",
  "confidence": 0.97,
  "missing_slots": [],
  "entities": {
    "device_query": ["9010L"],
    "customer_name": "莱森",
    "purpose": "测试",
    "borrow_start_at": "2026-07-13T09:00:00+08:00",
    "borrow_end_at": "2026-07-14T18:00:00+08:00"
  },
  "next_action": "create_borrow_draft"
}
```

### 8.3 会话原则

1. 每个飞书用户一个活跃会话。
2. 会话上下文保存已识别槽位、候选设备、待确认草稿 ID。
3. 会话默认 30 分钟过期，过期后需重新建立上下文。
4. 一旦用户发起明显新问题，系统优先尝试清理旧上下文，避免串单。

## 9. 工具接口设计

模型只能调用结构化工具，工具由业务服务层实现。

### 9.1 查询工具

- `search_devices(query, status, category)`
- `get_device_status(device_id)`
- `check_device_availability(device_ids, start_at, end_at)`
- `suggest_alternative_devices(device_id, start_at, end_at)`
- `list_user_borrowings(user_id, status)`
- `get_order_detail(order_id)`

### 9.2 草稿与确认工具

- `match_device_alias(text)`
- `create_borrow_draft(requester_id, devices, customer_name, purpose, start_at, end_at)`
- `update_borrow_draft(draft_id, patch)`
- `build_confirmation_card(draft_id)`
- `cancel_draft(draft_id)`

### 9.3 正式执行工具

- `submit_borrow_request(draft_id)`
- `approve_borrow_order(order_id, approver_id)`
- `reject_borrow_order(order_id, approver_id, reason)`
- `mark_order_shipped(order_id, operator_id, attachments)`
- `register_return(order_id, item_ids, operator_id, attachments)`
- `confirm_warehouse(order_id, item_ids, operator_id, attachments)`
- `create_maintenance_order(device_id, reason, estimated_repair_time, operator_id)`
- `complete_maintenance_order(maintenance_order_id, operator_id, result_summary)`

### 9.4 会话工具

- `load_agent_session(feishu_open_id, chat_id)`
- `save_agent_session(session_id, context_json)`
- `clear_agent_session(session_id)`

## 10. 飞书交互流程

### 10.1 查询流程

1. 用户发送查询消息。
2. 系统做验签和身份映射。
3. Agent 调用 DeepSeek 识别意图。
4. 若设备名不唯一，系统追问澄清。
5. 若设备唯一，调用查询工具并直接回复。

### 10.2 借用流程

1. 用户发送借用需求。
2. Agent 提取设备、客户、用途、时间。
3. 若字段不全，继续追问。
4. 字段齐全后创建借用草稿。
5. 系统向用户发送确认卡片。
6. 用户确认后，正式提交借用申请。
7. 管理员收到审批卡片。
8. 审批通过后，单据进入待发货状态。

### 10.3 发货流程

1. 管理员通过飞书发起发货或点击发货卡片。
2. 系统校验借用单状态是否为已审批待发货。
3. 系统发送管理员确认卡片。
4. 管理员确认后执行发货。
5. 设备状态更新为借出。

### 10.4 归还流程

1. 用户发送归还消息。
2. 系统匹配该用户当前借出中的借单。
3. 若匹配到多条候选，先提示用户选择。
4. 系统发送归还确认卡片。
5. 用户确认后登记归还。
6. 设备状态更新为已归还待入库。
7. 管理员收到待入库提醒。

### 10.5 入库流程

1. 仓管或管理员发起入库。
2. 系统校验设备状态为已归还待入库。
3. 系统发送管理员确认卡片。
4. 管理员确认后完成入库。
5. 设备状态更新为在库。

### 10.6 维修流程

1. 管理员发起维修登记。
2. 系统校验设备当前可进入维修。
3. 创建维修单，状态更新为维修中。
4. 维修完成后，管理员发起维修完成操作。
5. 系统确认后将设备恢复为在库，并关闭维修单。

## 11. 规则与风控设计

### 11.1 基础规则

1. 非在库设备不能新建借用。
2. 同一时间段内，同一设备不能被重复预约。
3. 借用、发货、归还、入库、维修必须符合状态机约束。
4. 发货、入库、维修动作必须校验执行人角色。
5. 归还必须绑定到有效借单。

### 11.2 幂等规则

1. 同一卡片按钮重复点击不得重复执行。
2. 同一条飞书事件必须去重。
3. 所有关键写操作都应支持幂等键或事件唯一键。

### 11.3 审计规则

所有正式执行动作必须记录：

1. 谁触发
2. 从哪个渠道触发
3. 触发前状态
4. 触发后状态
5. 原始消息
6. 模型解析结果
7. 实际调用的工具和参数

## 12. 网页后台定位

网页后台在一期仍然保留，但职责改变为：

1. 设备总览与搜索
2. 管理员审批与兜底操作
3. 审计日志查看
4. 对话追踪
5. 异常单处理
6. 数据纠错
7. 报表导出

网页后台不再是普通用户主要操作入口。

## 13. 迁移策略

### 13.1 数据迁移

1. 设计 PostgreSQL schema。
2. 编写 Excel 导入脚本。
3. 导入设备、活动日志、借用申请、维修记录。
4. 对导入数据做唯一性、状态一致性和时间格式校验。
5. 迁移完成后，网页先切数据库读写。
6. 飞书智能体接入建立在数据库版本之上。

### 13.2 代码迁移

现有 [server.py](D:/gp_work/py/agent/仓管智能体/server.py) 中的业务原型不直接废弃，而是按职责拆分为：

1. `services/borrow.py`
2. `services/warehouse.py`
3. `services/maintenance.py`
4. `services/devices.py`
5. `agent/orchestrator.py`
6. `feishu/handlers.py`
7. `repositories/*.py`

### 13.3 Excel 退场方式

Excel 在一期结束后不再承担正式写入职责，只保留以下用途：

1. 一次性导入
2. 运营侧备份导出
3. 特殊人工审计参考

## 14. 分阶段实施计划

### 阶段 0：数据库化与服务重构

目标：

- 引入 PostgreSQL
- 完成 Excel 数据迁移
- 把现有业务逻辑抽成服务层
- 网页后台改为读写数据库

验收标准：

- 网页功能与当前能力等价
- 主流程不再依赖 Excel

### 阶段 1：飞书接入与查询能力

目标：

- 飞书消息接入
- 用户身份映射
- 查询类自然语言问答

验收标准：

- 支持设备状态查询、借用查询、维修查询

### 阶段 2：借用与审批

目标：

- 借用草稿、多轮追问、用户确认
- 管理员审批卡片
- 冲突检测与替代设备推荐

验收标准：

- 用户可在飞书完整发起借用申请并进入审批

### 阶段 3：发货、归还、入库

目标：

- 打通借用单生命周期闭环
- 支持附件与归还确认

验收标准：

- 一笔借单可完整经历审批、发货、归还、入库

### 阶段 4：维修与主动提醒

目标：

- 接入维修单流程
- 上线到期提醒、逾期催还、维修跟踪提醒

验收标准：

- 维修闭环与定时提醒可正常工作

### 阶段 5：主入口切换

目标：

- 飞书成为主入口
- 网页退居后台

验收标准：

- 普通用户绝大多数业务通过飞书完成

## 15. 测试与验证策略

### 15.1 单元测试

覆盖以下内容：

1. 设备别名匹配
2. 借用冲突检测
3. 状态机校验
4. 权限判断
5. 幂等控制

### 15.2 集成测试

覆盖以下链路：

1. 借用申请到审批
2. 发货到归还到入库
3. 维修登记到维修完成
4. 飞书卡片回调到数据库状态变更

### 15.3 对话测试

建立高频中文样例集，例如：

1. “我下周一到周二借 9010L 给莱森做测试”
2. “9010L 在库吗”
3. “我把 9010L 还了”
4. “把莱森那单发出去”
5. “9010L 镜头异常，送修三天”

验证 DeepSeek 的意图识别、槽位提取和追问行为。

## 16. 风险与缓解措施

### 16.1 模型理解偏差

风险：

- 错误识别设备或时间范围。

缓解：

- 强制结构化输出。
- 关键写操作先确认。
- 设备名不唯一时强制澄清。

### 16.2 业务重复执行

风险：

- 重复点击卡片或重复接收飞书事件导致重复写入。

缓解：

- 引入幂等键、事件去重表和事务锁。

### 16.3 数据迁移脏数据

风险：

- Excel 中历史数据状态不一致。

缓解：

- 编写迁移校验脚本。
- 对异常记录生成人工处理清单。

### 16.4 会话串扰

风险：

- 用户多轮对话上下文混淆。

缓解：

- 引入会话超时。
- 识别新话题时主动清上下文。
- 草稿和正式单据严格区分。

## 17. 结论

本方案将当前网页型仓管平台升级为飞书中的设备管理智能体，核心思路不是“让模型直接做业务”，而是“让模型理解自然语言，让系统用结构化工具执行业务”。一期最重要的三件事是：

1. 把 Excel 换成 PostgreSQL。
2. 把飞书变成业务主入口。
3. 把 DeepSeek 控制在理解、提取、追问和工具编排职责内。

只要以上三点落稳，系统就会从“有网页的管理平台”真正演进成“可用、可控、可审计的仓管智能体”。
