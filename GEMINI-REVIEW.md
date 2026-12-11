# Gemini 代码评审报告：牛马合同生成器 测试版 1.0（GitHub 版）

- 评审对象：https://github.com/Sadrzd/niuma-contracts（2026-12-11 11:08 克隆，112 个文件）
- 评审模型：Gemini 4 Neon（Pro），对话 https://gemini.google.com/app/a9b15fef60415783
- 评审时间：2026-12-11 11:17 CST
- 评审依据：仓库完整源码纯文本（源码汇总_v2.txt）+ 需求汇总 + 上一轮评审的 5 个严重问题与 6 个已知问题
- 原始评审问题：逐项核对 6 大需求要点、复核上一轮 5 个严重问题、确认 6 个已知问题、列出新发现问题和修复优先级

## 评审结论：部分通过

上一轮的 5 个严重问题已有 4 个完成修复、1 个部分修复（补齐了模板实物与依赖，但仍缺打包脚本），且新增了 6 个单元测试文件，代码质量比旧版有明显提升。但当前版本仍存在 3 个 P0 级功能/数据链 Bug（“删除本步文件”实际失效且谎报成功、_ui_to_data 副作用锁死手改标志、seal_bid_date 兜底污染 valid_sign），建议修复 P0 与 P1 问题后再打包发版。

## 一、上一轮 5 个严重问题复核

| 编号 | 上一轮问题 | 复核结果 | 代码位置与证据 |
|---|---|---|---|
| (1) | 第⑦步“招标文件盖章日期”绑错变量 | 已修 | ui.py _build_step_rest 已改为绑定 tender_seal_date，接回 <<ComboboxSelected>> 调用 _sync_apply_dates() 及双向 _mirror_date trace，tools/test_gui.py 已加回归断言。 |
| (2) | “新建项目”不清旧数据 | 已修 | ui.py _reset_project 已清空 29 个字段（含 contractor、pm_name、payment、duration、warranty、tax_rate、seal_bid_date、tender_seal_date 等）及 done_steps、manual 等状态。 |
| (3) | GitHub 同步丢数据 & Token 明文进 .git/config | 已修 | core/gitsync.py 改用临时 GIT_ASKPASS 脚本传 Token、远程 URL 仅存裸地址、移除 -f 强推、拉取前导出 .patch 且分叉 reset 前创建 备份_时间戳 分支；tests/test_gitsync_static.py 覆盖静态检查。 |
| (4) | 竣工日期多算一天 | 已修 | core/models.py chain_end 与 ui.py _fill_defaults、_ui_to_data 均已改为 timedelta(days=max(0, days - 1))，tests/test_date_chain.py 已覆盖。 |
| (5) | 安装包与模板无法验证 | 部分修 | 仓库已补齐 templates/docx/（18 个）、templates/xlsx/（3 个）、templates/static/ 及 contracts.json/others.json，requirements.txt 已补 pypdf/pdfplumber/pdfminer.six；但仍无 PyInstaller 打包脚本（.spec/.bat/Workflow），且 gitsync.py 的 GITIGNORE 忽略了 *.spec。 |

## 二、上一轮 6 个已知问题现状确认

- **ui.py 体积大且有重复方法：已缓解。** 已清理约 1,170 行重复定义（3,865 行 → 2,694 行），但单文件仍偏重。
- **状态散落三处不同步：未根治。** ui.v、ProjectData、config.json 三处仍存在耦合，且 _ui_to_data 的自动回写会破坏 manual 手改锁（见下文新问题 #2）。
- **config.json 明文存 Token/Key：仍在。** ai_key、git_token 仍明文落盘，目前仅靠 .gitignore 排除 config.json 防误传。
- **占位符正则替换边界多：已改善。** core/docxfiller.py 已修复缺键残留 {{}} 和 {{ 带空格 }} 问题，并补充了 tests/test_docxfiller.py。
- **OCR 依赖 Windows 自带引擎 + PowerShell：仍在。** 属于架构选型，已做无 PowerShell/无中文语言包时的报错提示。
- **模板二进制 docx 与代码脱节：已显著改善。** 新增 tests/test_template_contract.py，会自动扫描 templates/docx/*.docx 中的全部占位符并与 ProjectData.tokens() 核对。

## 三、6 大需求要点逐项核对

- **七步流程与单独生成：基本达标。** ①只读清单+建文件夹+原样拷贝；②可勾选 skip_audit 跳过；③content_source = "cost_sheet" 保护了核算表工程内容不被清单覆盖；④project_type/price_category 随 10 种合同类型联动（归类逻辑合理），预算与税率取核算表；⑤仅记信息不生成文件；⑥10 种合同模板齐全；⑦默认 9 项支持增删排序勾选。小瑕疵：第⑤步底部提示仍写着“生成：景观河道工程维护合同用章申请.xlsx”，第⑥步副标题仍写着“三种合同任选一种”。
- **日期链：核心属性（chain_apply/chain_start/chain_end/valid_sign）在 core/models.py 中逻辑正确，但 ui.py 的数据同步层破坏了日期链（见新问题 #2、#3）。**
- **识别与拖拽：支持 tkinterdnd2 拖拽；ocr_image_auto 实现 0/90/270/180 自动转正；despace_cjk 清除中文多余空格；_fix_paren_dash 处理括号内“一”转“-”；read_title 仅查前两行并校验关键词。缺陷：第③步拖拽文件未区分“核算表”与“综合单价表”（见新问题 #5）。**
- **格式要求：run 级替换保留下划线、apply_taxpayer_boxes 处理 Wingdings 方框（00FE/00A8）、tidy_text 清理付款方式中文标点前空格、大写金额颜色 #1B5E20（深墨绿）均已实现。注：施工合同“九、补充条款”与“8.2.3 填无”属于二进制 .docx 模板内部排版，纯文本源码中无法直接核验。**
- **其它功能：项目管理（列出/打开/删进回收站）、模板替换、AI 核对、GitHub 同步、一键打印（份数 1/1/6/6/3 + Excel 横向压一页宽）均已实现。严重缺陷：“删除本步文件”完全失效（见新问题 #1）。**
- **明确否决项：已遵守。软件不生成工程量清单和综合单价；界面保持原版 vista 风格，core/theme.py 未启用。**

## 四、新发现的问题（按严重程度排序）

### P0 — 严重（功能失效或破坏核心数据）

#### 1. “删除本步文件（重做）”实际删不掉文件，还会谎报成功

- 位置：core/recycle.py 第 15 行 & ui.py _delete_step 第 940 行。
- 原因：recycle.py 的 PowerShell 脚本调用的是 FileSystem::DeleteDirectory，只能删文件夹；而 _delete_step 传给它的是单个 .docx/.xlsx 文件路径，执行必然报错返回 (False, "ERR:...")。ui.py 写的是 `if not send_to_recycle_bin(os.path.join(out, n)):`——由于返回的是非空二元组，在 Python 中永远为 True，错误被完全吞掉，程序照常清空 outputs 并弹窗提示“删掉 N 个文件”。
- 修复：recycle.py 中根据 Test-Path -PathType Container 分别调用 DeleteDirectory 和 DeleteFile；ui.py 改为 `ok_del, err = send_to_recycle_bin(...)`，判断 `if not ok_del:`。

#### 2. _ui_to_data() 副作用污染 self.manual 手改锁，且违规硬塞 10 天默认工期

- 位置：ui.py _ui_to_data 第 999–1014 行。
- 原因：_ui_to_data() 在每次保存、生成、甚至 _out_dir() 时都会被调用。它在里面直接执行 self.v["start_date"].set(...) 和 self.v["end_date"].set(...)，但没有加 self._loading = True 保护，会立刻触发 _init_manual_traces 的回调，把自动算出的 start_date/end_date 永久写进 self.manual！此后用户再改签订日期或工期，开工/竣工日期再也不会自动更新。此外，第 1010 行写着 `_n = max(1, duration_days(p.duration) or 10)`，与 models.py“工期认不出来不硬塞 10 天”的设计矛盾。
- 修复：删除 _ui_to_data() 里回写 self.v 和算日期链的逻辑，日期链统一交给 ProjectData 的 chain_start/chain_end 计算；如确需在 UI 回显，必须包裹在 self._loading = True 中。

#### 3. 加载/初始化时 seal_bid_date 误用 sign_date 兜底，导致 valid_sign 失效

- 位置：ui.py _sync_ui_from_data_inner 第 1068–1069 行。
- 原因：`"seal_bid_date": (p.seal_bid_date or p.seal_date or p.sign_date).isoformat()`。当项目没有中标通知书日期时，这段代码会把 sign_date 填进 seal_bid_date，导致 p.sign_date <= p.seal_bid_date 成立，ProjectData.valid_sign 直接返回 None，进而让 chain_start 无法从签订日期推导。
- 修复：改为 `"seal_bid_date": p.seal_bid_date.isoformat() if p.seal_bid_date else ""`，绝不用 sign_date 兜底。

### P1 — 高危（影响真实业务使用）

#### 4. 默认项目经理电话少了一位数字

- 位置：ui.py _sync_ui_from_data_inner 第 1045 行。
- 原因：硬编码了 "1364201276"（10 位），而文件顶部 PM_DEFAULT 为 "13642101276"（11 位）。若 config.json 为空，生成的招标任务书里电话号码会直接少一位。

#### 5. 第③步拖拽文件无法区分“核算表”与“综合单价表”

- 位置：ui.py _handle_dropped 第 869–871 行。
- 原因：`if step == "price": self._apply_price_doc(first); return`。用户如果在第③步把核算部给的《工程施工费用核算表》PDF/照片拖进窗口，会被当成综合单价表处理，不会走 _apply_cost_sheet，导致工程名称/施工项目全称/工程内容无法自动提取、也不会存档为“核算表”。
- 修复：在第③步拖拽时，根据文件类型（PDF/图片优先走 _apply_cost_sheet，或按文件名/内容含“核算表”分流）或弹窗让用户二选一。

#### 6. 新建项目未清空 self._created_dir，可能导致误重命名上一个项目的文件夹

- 位置：ui.py _reset_project 第 1190 行附近。
- 原因：_created_dir 记录了第①步建好的文件夹路径，_gen() 时 _sync_folder_name() 会把 _created_dir 重命名为新文件夹名。_reset_project() 没清 self._created_dir = ""，导致新建项目后一生成，可能把上一个项目的文件夹直接改名。

#### 7. 服务期间占位符未走日期链

- 位置：core/models.py tokens() 第 441–442 行。
- 原因：使用的是 self.start_date 和 self.end_date，而非 self.chain_start 和 self.chain_end，若用户只填了签订日期和工期，绿植租摆等合同的 {{服务期间}} 会为空。

### P2 — 中/低危（体验与维护性）

#### 8. _fix_paren_dash 半角括号分支漏掉正常词保护

- 位置：core/reader.py 第 527 行。
- 原因：全角括号 （...） 保护了 第/统一/唯一/十一/二十，但半角括号 (...) 分支直接无条件替换，(第一排污口) 仍会被误改成 (第-排污口)。

#### 9. 界面文案残留

- ui.py 第⑤步底部标签仍写“生成：景观河道工程维护合同用章申请.xlsx”；第⑥步副标题仍写“三种合同任选一种”（实际为 10 种）。

#### 10. 打包脚本缺失与仓库卫生

- 建议补充 build.spec / build.bat（并在 gitsync.py 的 GITIGNORE 中移除 *.spec）；清理未启用的 core/theme.py 以及根目录的 源码汇总*.txt 等大体积临时文件。

## 五、修复优先级建议

### 立即修复（发版前必改，约 30 分钟）

- 修 core/recycle.py 支持删单文件 + 修 ui.py _delete_step 解包元组返回值；
- 删掉 ui.py _ui_to_data() 中回写 self.v 和硬塞 10 天的代码；
- 修 ui.py _sync_ui_from_data_inner 中 seal_bid_date 兜底逻辑和 pm_phone 少一位的拼写错误；
- 在 _reset_project() 中补上 self._created_dir = ""。

### 短期完善（下个小版本）

- 补齐第③步拖拽分流（区分核算表与综合单价表）；
- models.py 服务期间 改用 chain_start/chain_end，reader.py 半角括号补齐保护；
- 修正第⑤/⑥步残留文案，补充 PyInstaller 打包脚本并在 tests/ 中新增 _delete_step 和 seal_bid_date 空值加载的回归用例。
