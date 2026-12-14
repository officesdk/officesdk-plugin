---
name: excel-inventory
description: 记录库存、物料入库领用和可续填台账，用 Excel 公式自动计算剩余数量。Create editable inventory and stock ledgers with running balances. 用户只要聊天文字或指定其他工具时除外。
---

按 [OfficeSDK 原件编辑规范](../officesdk/SKILL.md) 执行。用户未指定格式时，按上述用途选择文件类型。未获授权不向他人发送。

用 officesdk_open 打开工作簿。新建时用相对路径和 create=true。入库与领用用数字，按物料累计，不覆盖手填行。给下一行保留结余公式，未登记时留空。保存前回读首笔结果和下一行公式。

沿用同一视图调用 officesdk_read、officesdk_edit 和 officesdk_save。仅在确认保存成功后用 officesdk_deliver_files 交付。未挂载时遵循原件编辑规范，不重复建稿。
