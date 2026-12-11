# Gemini 修复方案：牛马合同生成器逻辑 + OCR（2026-12-11 11:20 CST）

来源：Gemini 4 Neon（Pro），对话 https://gemini.google.com/app/a9b15fef60415783
背景：基于 Gemini 评审报告（GEMINI-REVIEW.md）出的逐项修复方案，含 7 个逻辑问题 + 4 项 OCR 改进，均具体到文件、行号、改前改后代码。

---

## 第一部分：7 个逻辑问题逐项修复方案

### 1. “删除本步文件”删不掉且谎报成功

修改位置：core/recycle.py（_SCRIPT 字符串内第 14–21 行）和 ui.py（_delete_step 内回收站调用处）

改前代码（core/recycle.py）：

```powershell
Add-Type -AssemblyName Microsoft.VisualBasic | Out-Null
[Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
    $Path,
    [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
    [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
[Console]::Out.Write("OK")
```

改后代码（core/recycle.py）：

```powershell
Add-Type -AssemblyName Microsoft.VisualBasic | Out-Null
if (Test-Path -LiteralPath $Path -PathType Container) {
    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
        $Path,
        [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
        [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
} else {
    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
        $Path,
        [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
        [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
}
[Console]::Out.Write("OK")
```

改前代码（ui.py _delete_step）：

```python
for n in names:
    try:
        if not send_to_recycle_bin(os.path.join(out, n)):
            raise RuntimeError("回收站失败")
        ok += 1
    except Exception as e:
        fail.append(f"{n}：{e}")
```

改后代码（ui.py _delete_step）：

```python
for n in names:
    try:
        ok_del, err = send_to_recycle_bin(os.path.join(out, n))
        if not ok_del:
            raise RuntimeError(err or "回收站失败")
        ok += 1
    except Exception as e:
        fail.append(f"{n}：{e}")
```

验证方法：目前 tests/ 无覆盖。在 tests/test_recycle.py 补一个用例：在 tempfile.mkdtemp() 里建一个临时 .txt 文件和一个临时子目录，分别调用 send_to_recycle_bin(file_path) 和 send_to_recycle_bin(dir_path)，断言两者均返回 (True, ...) 且原路径 not os.path.exists(...)；再传不存在路径断言返回 (False, ...)。

### 2. _ui_to_data() 副作用污染 self.manual 手改锁，且硬塞 10 天默认工期

修改位置：ui.py _ui_to_data 中“日期链条”一段

改前代码：

```python
# 日期链条：用章申请 < 签订(工作日) < 开工(工作日)=签订+1 < 竣工=开工+工期
try:
    if p.sign_date:
        _wd = to_workday(p.sign_date)
        if _wd != p.sign_date:
            p.sign_date = _wd
            self.v["sign_date"].set(_wd.isoformat())
    if p.sign_date and (not p.start_date or p.start_date <= p.sign_date):
        p.start_date = to_workday(p.sign_date + timedelta(days=1))
        self.v["start_date"].set(p.start_date.isoformat())
    if p.start_date and not p.end_date:
        _n = max(1, duration_days(p.duration) or 10)
        p.end_date = p.start_date + timedelta(days=_n - 1)
        self.v["end_date"].set(p.end_date.isoformat())
except Exception:
    pass
```

改后代码（直接删掉回写 self.v 与硬塞 10 天的逻辑，日期推导完全交由 ProjectData.chain_start / chain_end）：

```python
# 日期链条统一由 ProjectData.chain_apply / chain_start / chain_end 计算，
# 这里不再反向回写 self.v，避免误触发 trace 把自动值锁进 self.manual。
if p.sign_date:
    p.sign_date = to_workday(p.sign_date)
```

验证方法：在 tools/test_gui.py 补断言：清空 start_date/end_date，设置 sign_date="2026-12-01"、duration="尽快"，调用 app._ui_to_data() 后断言 "start_date" not in app.manual、"end_date" not in app.manual 且 p.chain_end is None；再把 sign_date 改为 "2026-12-03"、duration="5天内完工"，断言 app._ui_to_data().chain_start == date(2026, 12, 4)、chain_end == date(2026, 12, 8)。

### 3. seal_bid_date 误用 sign_date 兜底导致 valid_sign 失效

修改位置：ui.py _sync_ui_from_data_inner

改前代码：

```python
"seal_bid_date": (p.seal_bid_date or p.seal_date or p.sign_date).isoformat()
if (p.seal_bid_date or p.seal_date or p.sign_date) else "",
```

改后代码：

```python
"seal_bid_date": p.seal_bid_date.isoformat() if p.seal_bid_date else "",
```

验证方法：在 tools/test_gui.py 补断言：构造 ProjectData(sign_date=date(2026, 12, 1), seal_bid_date=None)，赋给 app.data 并调用 app._sync_ui_from_data()，断言 app.v["seal_bid_date"].get() == ""，且 app._ui_to_data().valid_sign == date(2026, 12, 1)。

### 4. 默认项目经理电话少一位

修改位置：ui.py _sync_ui_from_data_inner

改前代码：

```python
"pm_phone": p.pm_phone or s.get("pm_phone") or "1364201276",
```

改后代码：

```python
"pm_phone": p.pm_phone or s.get("pm_phone") or PM_DEFAULT[0]["phone"],
```

验证方法：在 tools/test_gui.py 补断言：assert len(app.v["pm_phone"].get()) == 11（当 pm_phone 未自定义时应为 "13642101276"）。

### 5. 新建项目未清空 self._created_dir

修改位置：ui.py _reset_project

改前代码：

```python
self.source_files = []
self.list_path = None
self._short_auto = True
```

改后代码：

```python
self.source_files = []
self.list_path = None
self.project_file = None
self._created_dir = ""
self._short_auto = True
```

验证方法：在 tools/test_gui.py 的“新建项目清空”回归块里补两行：先设 app._created_dir = r"C:\old_dir"，调用 app._reset_project() 后断言 assert app._created_dir == ""。

### 6. 服务期间占位符未走日期链

修改位置：core/models.py ProjectData.tokens()

改前代码：

```python
"服务期间": (f"{cn_date(self.start_date)} 至 {cn_date(self.end_date)}"
             if self.start_date and self.end_date else ""),
```

改后代码：

```python
"服务期间": (f"{cn_date(self.chain_start)} 至 {cn_date(self.chain_end)}"
             if self.chain_start and self.chain_end else ""),
```

验证方法：在 tests/test_date_chain.py 补一个用例：p = ProjectData(sign_date=date(2026, 12, 1), duration="签订合同后5天内完工")，断言 p.tokens()["服务期间"] == "2026年12月2日 至 2026年12月6日"。

### 7. 第③步拖拽分不清“核算表”与“综合单价表”

修改位置：ui.py _handle_dropped

改前代码：

```python
if step == "price":
    self._apply_price_doc(first)
    return
```

改后代码（Excel 走综合单价表；PDF/图片按文件名或默认走核算表，避免把核算表当单价表丢掉工程名称和工程内容）：

```python
if step == "price":
    k = reader.kind_of(first)
    fname = os.path.basename(first)
    if k == "excel" or any(w in fname for w in ("单价", "报价")):
        self._apply_price_doc(first)
    elif k in ("pdf", "image") or "核算" in fname:
        self._apply_cost_sheet(first)
    else:
        self._apply_price_doc(first)
    return
```

验证方法：手动或单元测试验证：停在第③步时，分别拖入 核算表.pdf / 核算表.jpg 应触发 _apply_cost_sheet（更新“基本信息”并存档为 核算表.*），拖入 综合单价.xlsx 应触发 _apply_price_doc（回填单价并存档为 综合单价.xlsx）。

---

## 第二部分：文字识别（OCR）准确率落地改进方案

保持现有架构（Windows 自带 Windows.Media.Ocr + PowerShell + 已安装的 Pillow），不引入任何新依赖、不改动界面外观。

### 1. 图像预处理增强（core/ocr.py prepare_image）

当前 prepare_image 只做了宽度不足 1600 时的放大，没有处理手机拍照 EXIF 旋转、低对比度扫描件、以及红章遮挡文字（工程核算表和中标通知书最常见的识别杀手）。

具体做法：

- 用 ImageOps.exif_transpose(im) 先按 EXIF 信息摆正手机照片；
- 生成常规增强图：转灰度 + ImageOps.autocontrast + 适度提升对比度/锐度；
- 新增 prepare_red_free(path)：提取 RGB 的红色通道（R 通道）作为灰度图——因为红章在 R 通道里亮度接近白色，能直接把盖在金额、公司名、日期上的红章“抹掉”，同时保留黑色印刷字。

代码位置：core/ocr.py 替换 prepare_image 并新增 prepare_red_free：

```python
def prepare_image(path, min_width=1800, max_side=4000, remove_red=False):
    """返回适合 OCR 的图片路径：EXIF 摆正 + 放大 + 对比度增强；remove_red=True 可去红章。"""
    try:
        from PIL import Image, ImageEnhance, ImageOps
    except ImportError:
        return path
    try:
        im = ImageOps.exif_transpose(Image.open(path))
        w, h = im.size
        scale = min(min_width / max(w, 1), max_side / max(w, h, 1))
        if scale > 1.0:
            im = im.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
        if remove_red:
            # 红章在 R 通道接近白色，可有效消除红章对黑字的遮挡
            gray = im.convert("RGB").split()[0]
        else:
            gray = im.convert("L")
        gray = ImageOps.autocontrast(gray, cutoff=1)
        gray = ImageEnhance.Contrast(gray).enhance(1.4)
        gray = ImageEnhance.Sharpness(gray).enhance(1.4)

        d = os.path.join(tempfile.gettempdir(), "shuiwu_ocr")
        os.makedirs(d, exist_ok=True)
        tag = "nored_" if remove_red else "prep_"
        out = os.path.join(d, tag + os.path.basename(path).rsplit(".", 1)[0] + ".png")
        gray.save(out)
        return out
    except Exception:
        return path
```

### 2. 多次识别取最优 & 质量评分替代置信度（core/ocr.py ocr_image_auto）

关于置信度：Windows WinRT 的 Windows.Media.Ocr.OcrWord 不提供逐词置信度（confidence）字段，因此不能直接读引擎置信度。

落地替代方案：在 Python 侧写一个 _ocr_score(data) 质量打分函数，用有效中文/数字字数 + 业务关键词命中分 − 乱码符号扣分来评估每次识别的质量，同时解决当前 len(words) >= 20 导致横屏/倒置图片被误放行的问题。

代码位置：core/ocr.py 替换 ocr_image_auto：

```python
_OCR_KEYWORDS = ("工程", "项目", "合计", "含税", "税率", "中标", "有限公司", "金额", "单价", "数量", "日期")


def _ocr_score(data):
    """WinRT OCR 无置信度字段，用中文/数字密度 + 业务关键词命中率打分。"""
    if not data or not data.get("ok"):
        return -1.0
    text = "".join(data.get("lines") or [])
    if not text:
        return 0.0
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    digits = sum(1 for ch in text if ch.isdigit())
    kw = sum(1 for k in _OCR_KEYWORDS if k in text)
    junk = sum(1 for ch in text if ch in "|¦~`^_\\")
    return cjk * 2.0 + digits * 0.8 + kw * 15.0 - junk * 2.0


def ocr_image_auto(path, min_score=80.0):
    """自动转正 + 去红章对比，按综合质量分取最优结果。"""
    prep = prepare_image(path, remove_red=False)
    best = ocr_image(prep)
    best_score = _ocr_score(best)

    # 若原方向分数偏低，尝试 90/270/180 旋转
    if best_score < min_score:
        try:
            from PIL import Image
            base = Image.open(prep).convert("RGB")
            for rot in (90, 270, 180):
                tmp = prep + f".rot{rot}.png"
                try:
                    base.rotate(-rot, expand=True).save(tmp)
                    d2 = ocr_image(tmp)
                    sc = _ocr_score(d2)
                    if sc > best_score:
                        d2["rotated"] = rot
                        best, best_score = d2, sc
                finally:
                    if os.path.exists(tmp):
                        os.remove(tmp)
        except Exception:
            pass

    # 若未命中核心关键词，再试一次“去红章”版本，取高分
    best_text = "".join(best.get("lines") or [])
    if not any(k in best_text for k in ("含税", "中标", "合计")):
        nored = prepare_image(path, remove_red=True)
        rot = best.get("rotated", 0)
        if rot:
            try:
                from PIL import Image
                Image.open(nored).rotate(-rot, expand=True).save(nored)
            except Exception:
                pass
        d_nr = ocr_image(nored)
        if _ocr_score(d_nr) > best_score:
            d_nr["rotated"] = rot
            best = d_nr

    best["quality_score"] = round(best_score, 1)
    return best
```

注：core/reader.py 的 _ocr_image_file 中可直接调用 ocr.ocr_image_auto(path)（不再需要先手动调 ocr.prepare_image）。

### 3. 后处理纠错规则（core/reader.py _fix_paren_dash & _clean_ocr）

修补 _fix_paren_dash 半角括号误伤（评审 P2 #8）：把全角括号的 第/统一/唯一/十一/二十 保护提取成共用函数，同时作用在 （...） 和 (...) 上。

扩充 _clean_ocr 常见错字与数字纠错：针对武清区园林/水务文档高频 OCR 错字（如 丨/匚 误认 工、年份里的 O/o 误认 0、数字间夹杂空格）做定点清洗。

代码位置：core/reader.py 替换 _fix_paren_dash 和 _clean_ocr：

```python
def _fix_paren_dash(s):
    """括号里地名之间的“一/—/–”统一成半角 -，保护“第一/统一”等正常词。"""
    def _fix_inner(inner):
        if re.match(r"^(第|统一|唯一|十一|二十|一|二)", inner):
            return inner
        return re.sub(r"(?<=[\u4e00-\u9fa5])\s*[一—–－]\s*(?=[\u4e00-\u9fa5])", "-", inner)

    s = re.sub(r"（([^（）]{2,40})）", lambda m: "（" + _fix_inner(m.group(1)) + "）", s)
    s = re.sub(r"\(([^()]{2,40})\)", lambda m: "(" + _fix_inner(m.group(1)) + ")", s)
    return s


def _clean_ocr(s):
    s = s or ""
    for a, b in (
        ("《匚", "工"), ("匚", "工"), ("丨", "工"), ("㈠", "一"),
        ("〔", "（"), ("〕", "）"), ("％", "%"),
        ("含税合汁", "含税合计"), ("安措赀", "安措费"),
        ("北运问", "北运河"), ("雍阳园休", "雍阳园林"),
    ):
        s = s.replace(a, b)
    # 修正年份里的 O/o -> 0（如 2O26年 -> 2026年）
    s = re.sub(r"2[0Oo](\d{2})\s*年", lambda m: f"20{m.group(1)}年", s)
    # 合并数字内部被 OCR 拆开的空格（如 "17 750. 00" -> "17750.00"）
    s = re.sub(r"(?<=\d)[ \t]+(?=\d)", "", s)
    s = re.sub(r"(?<=\d)[ \t]*\.[ \t]*(?=\d)", ".", s)
    return _fix_paren_dash(s)
```

### 4. 关键字段专项校验（core/reader.py parse_award & extract_cost_sheet_info）

中标通知书日期防抓错（parse_award）：当前 AWARD_DATE.search(flat) 只取全文第一个日期，很容易抓成正文里的“招标日期”或“项目年份”而非落款日期。改为：先找带“日期：”标签的日期，否则取全文最后一个合法年份（2020–2035）的日期。

```python
# 替换 parse_award 末尾的日期提取
from datetime import date as _date
all_dates = []
for m in AWARD_DATE.finditer(flat):
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if 2020 <= y <= 2035:
        try:
            all_dates.append(_date(y, mo, d))
        except ValueError:
            pass
if all_dates:
    res["date"] = all_dates[-1]   # 落款日期通常在文末
```

金额合理性校验（parse_award 与 extract_cost_sheet_info）：提取出金额后，过滤掉明显异常的值（如 <= 0 或 > 1e8）；在 extract_cost_sheet_info 中，若同时识别出“不含税金额”和“税率”但没识别出“含税合计”，可用 round(不含税 * (1 + 税率/100), 2) 做兜底推算，避免金额留空。

测试补充：在 tests/test_reader_regex.py 中新增 3 个用例覆盖上述规则：test_paren_dash_halfwidth_keeps_normal_words("(第一排污口)")、test_clean_ocr_year_and_spaced_num("2O26年 含税合汁：17 750. 00元")、test_award_prefers_last_date（正文含招标日 + 文末含落款日，断言取落款日）。
