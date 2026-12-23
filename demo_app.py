import os
import re
import json
import time
import logging
from datetime import datetime
from io import BytesIO
from pathlib import Path
import uuid

import requests
import openpyxl
import streamlit as st
from dotenv import load_dotenv

import lark_oapi as lark
from lark_oapi.api.contact.v3 import BatchGetIdUserRequest, BatchGetIdUserRequestBody
from lark_oapi.api.contact.v3 import BasicBatchUserRequest, BasicBatchUserRequestBody
from lark_oapi.api.approval.v4 import CreateInstanceRequest, InstanceCreate
from requests_toolbelt import MultipartEncoder

# ── Logging Setup ───────────────────────────────────────────────
LOG_DIR = Path(__file__).parent / "log"
LOG_DIR.mkdir(exist_ok=True)
TEMPLATE_PATH = Path(__file__).parent / "templates" / "外包人员工资发放表模板.xlsx"

logger = logging.getLogger("submit_approval_feishu")
logger.setLevel(logging.DEBUG)

# File handler: all debug messages go to a daily rotating file
log_file = LOG_DIR / f"app_{datetime.now().strftime('%Y%m%d')}.log"
fh = logging.FileHandler(log_file, encoding="utf-8")
fh.setLevel(logging.DEBUG)

# Console handler: info and above
ch = logging.StreamHandler()
ch.setLevel(logging.INFO)

formatter = logging.Formatter(
    "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
)
fh.setFormatter(formatter)
ch.setFormatter(formatter)
logger.addHandler(fh)
logger.addHandler(ch)

# ── Environment ─────────────────────────────────────────────────
load_dotenv()

DEFAULT_CONFIG = {
    "excel": {
        "title_row": 1,
        "unit_name_row": 0,
        "header_start_row": 2,
        "header_row_count": 3,
        "summary_row_marker": "合计",
        "unit_name_patterns": [
            r"(?:单位名称[：:]|[名称][：:]\s*)(.+?)(?:\s|$)"
        ],
        "title_unit_suffixes": [
            "有限公司", "股份公司", "分公司", "公司", "集团",
            "医院", "卫生院", "诊所",
            "研究院", "研究所", "学院", "大学", "学校",
            "中心", "管委会", "事业部", "处", "局"
        ],
        "title_unit_allowed_chars": r"[一-龥A-Za-z0-9（）()·\-—]",
        "title_unit_patterns": [],
        "columns": {
            "transfer_total": {
                "keywords": ["转款合计"],
                "label": "转款合计"
            },
            "deduction_total": {
                "keywords": ["扣款合计"],
                "label": "扣款合计"
            },
            "personal_tax": {
                "keywords": ["个人所得税", "个税"],
                "label": "个人所得税"
            },
            "adjustment": {
                "keywords": ["个人其他调整"],
                "label": "个人其他调整"
            },
            "personal_debt": {
                "keywords": ["个人欠款"],
                "label": "个人欠款"
            },
            "personal_proxy_fee": {
                "keywords": ["个人承担代理费"],
                "label": "个人承担代理费"
            },
            "union_fee": {
                "keywords": ["扣工会会费", "工会会费"],
                "label": "扣工会会费"
            },
            "pay_cash": {
                "keywords": ["交纳现金", "缴纳现金"],
                "label": "交纳现金"
            },
            "net_total": {
                "keywords": ["实发工资"],
                "label": "实发工资"
            },
            "tax_and_fee": {
                "keywords": ["税费"],
                "label": "税费"
            }
        },
        "extra_summary_rows": {
            "overpayment_offset": {
                "keywords": ["溢缴款抵扣"],
                "label": "溢缴款抵扣"
            },
            "party_a_transfer": {
                "keywords": ["甲方转款"],
                "label": "甲方转款"
            }
        }
    },
    "validation": {
        "enabled": True,
        "strict": True,
        "tolerance": 0.00,
        "write_back_sheet": True,
        "write_back_sheet_name": "验证结果",
        "column_sum_checks": [
            {"column": "deduction_total"},
            {"column": "personal_tax"},
            {"column": "adjustment"},
            {"column": "pay_cash"},
            {"column": "net_total"},
            {"column": "tax_and_fee"}
        ],
        "row_formulas": [
            {
                "name": "转款合计 = 扣款合计 + 个人所得税 + 个人其他调整 + 个人欠款 + 个人承担代理费 + 扣工会会费 - 交纳现金 + 实发工资",
                "lhs": "transfer_total",
                "rhs_plus": ["deduction_total", "personal_tax", "adjustment", "personal_debt", "personal_proxy_fee", "union_fee", "net_total"],
                "rhs_minus": ["pay_cash"]
            }
        ],
        "extra_summary_checks": [
            {
                "name": "转款合计 = 溢缴款抵扣 + 甲方转款",
                "column": "transfer_total",
                "lhs_row_key": "summary",
                "rhs_plus_row_keys": ["overpayment_offset", "party_a_transfer"],
                "rhs_minus_row_keys": []
            }
        ],
        "required_signatures": [
            ["总经理签字", "财务审核", "业务审核"]
        ],
        "rule_sets": {
            "default": {
                "name": "通用规则（默认）",
                "description": "适用于标准工资表模板的通用验证规则",
                "column_sum_checks": [
                    {"column": "deduction_total"},
                    {"column": "personal_tax"},
                    {"column": "adjustment"},
                    {"column": "pay_cash"},
                    {"column": "net_total"},
                    {"column": "tax_and_fee"}
                ],
                "row_formulas": [
                    {
                        "name": "转款合计 = 扣款合计 + 个人所得税 + 个人其他调整 + 个人欠款 + 个人承担代理费 + 扣工会会费 - 交纳现金 + 实发工资",
                        "lhs": "transfer_total",
                        "rhs_plus": ["deduction_total", "personal_tax", "adjustment", "personal_debt", "personal_proxy_fee", "union_fee", "net_total"],
                        "rhs_minus": ["pay_cash"]
                    }
                ],
                "extra_summary_checks": [
                    {
                        "name": "转款合计 = 溢缴款抵扣 + 甲方转款",
                        "column": "transfer_total",
                        "lhs_row_key": "summary",
                        "rhs_plus_row_keys": ["overpayment_offset", "party_a_transfer"],
                        "rhs_minus_row_keys": []
                    }
                ]
            }
        },
        "auto_detect": {
            "enabled": True,
            "fallback_to_default": True
        }
    },
    "table_field": {
        "columns": [
            {"key": "report_name", "label": "报表名称"},
            {"key": "party_a_transfer", "label": "甲方转款"},
            {"key": "overpayment_offset", "label": "溢缴款抵扣"},
            {"key": "transfer_total", "label": "转款合计"},
            {"key": "tax_and_fee", "label": "税费"},
            {"key": "deduction_total", "label": "扣款合计"},
            {"key": "personal_tax", "label": "个人所得税"},
            {"key": "personal_debt", "label": "个人欠款"},
            {"key": "pay_cash", "label": "交纳现金"},
            {"key": "personal_proxy_fee", "label": "个人承担代理费"},
            {"key": "union_fee", "label": "扣工会会费"},
            {"key": "adjustment", "label": "个人其他调整"},
            {"key": "net_total", "label": "实发工资"}
        ]
    },
    "ui": {
        "template_name": "工资发放审批(手工做表)",
        "description": "上传手工编写的工资发放表,自动校验转账合计/扣款合计/个税/实发工资等数值并提交飞书OA审批"
    }
}


def load_config():
    config_path = os.path.join(os.path.dirname(__file__), "config.json")
    if not os.path.exists(config_path):
        return DEFAULT_CONFIG
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, IOError):
        return DEFAULT_CONFIG


CONFIG = load_config()


class FeishuClient:
    def __init__(self):
        app_id = os.getenv("FEISHU_APP_ID")
        app_secret = os.getenv("FEISHU_APP_SECRET")
        if not app_id or not app_secret:
            raise ValueError("FEISHU_APP_ID and FEISHU_APP_SECRET must be set in .env")
        self.client = lark.Client.builder() \
            .app_id(app_id) \
            .app_secret(app_secret) \
            .build()
        self.file_client = lark.Client.builder() \
            .app_id(app_id) \
            .app_secret(app_secret) \
            .domain("https://open.feishu.cn") \
            .build()

    def query_user_by_mobile(self, mobile):
        """手机号查询用户 open_id"""
        request = BatchGetIdUserRequest.builder() \
            .user_id_type("open_id") \
            .request_body(BatchGetIdUserRequestBody.builder()
                          .mobiles([mobile])
                          .include_resigned(False)
                          .build()) \
            .build()
        response = self.client.contact.v3.user.batch_get_id(request)
        if not response.success():
            print(f"batch_get_id failed: code={response.code}, msg={response.msg}")
            return None
        user_list = response.data.user_list
        if not user_list:
            return None
        return user_list[0].user_id  # 当 user_id_type=open_id 时，user_id 字段的值就是 open_id

    def get_user_department(self, open_id):
        """通过 basic_batch 获取用户姓名，返回 (department_id, name)"""
        request = BasicBatchUserRequest.builder() \
            .user_id_type("open_id") \
            .request_body(BasicBatchUserRequestBody.builder()
                          .user_ids([open_id])
                          .build()) \
            .build()
        response = self.client.contact.v3.user.basic_batch(request)
        if not response.success():
            logger.error("basic_batch failed: code=%s, msg=%s, log_id=%s",
                         response.code, response.msg, response.get_log_id())
            return None, None
        users = response.data.users or []
        if not users:
            logger.warning("basic_batch returned empty for open_id=%s", open_id)
            return None, None
        user = users[0]
        name = getattr(user, "name", "") or ""
        logger.info("basic_batch: name=%s", name)
        return "", name

    def upload_file_to_feishu(self, file_path, filename=None):
        """上传文件到飞书审批系统，返回 file_code"""
        filename = filename or os.path.basename(file_path)
        with open(file_path, "rb") as f:
            file_bytes = f.read()

        multi = MultipartEncoder(fields=[
            ("name", filename),
            ("type", "attachment"),
            ("content", (filename, file_bytes, "application/octet-stream")),
        ])

        request = lark.BaseRequest.builder() \
            .http_method(lark.HttpMethod.POST) \
            .uri("/approval/openapi/v2/file/upload") \
            .headers({"Content-Type": multi.content_type}) \
            .token_types({lark.AccessTokenType.TENANT}) \
            .body(multi) \
            .build()

        response = self.file_client.request(request)
        if response.raw.status_code != 200:
            print(f"upload failed: HTTP {response.raw.status_code}")
            return None
        try:
            payload = json.loads(response.raw.content)
        except Exception as e:
            print(f"upload failed: JSON parse error: {e}")
            return None
        if payload.get("code") != 0:
            print(f"upload failed: code={payload.get('code')}, msg={payload.get('msg')}")
            return None
        return payload["data"]["code"]  # file_code (UUID)

    def build_feishu_form(self, parsed_list, title, file_codes, remark="", flow_id="manual"):
        """
        构建飞书审批表单 JSON 字符串

        parsed_list: 从 parse_excel 返回的列表，每项是一个 dict（含 report_name, unit_name, transfer_total 等）
        title: 审批标题字符串
        file_codes: 上传文件返回的 file_code 列表（UUID 字符串列表）
        remark: 备注字符串
        flow_id: 审批流 ID（"manual" 或 "outsourcing" 等）

        返回: JSON 序列化后的字符串（飞书 API 要求 form 是字符串而非数组对象）
        """
        config = load_config()
        flows = config.get("flows", {})
        
        if flow_id in flows:
            feishu_form = flows[flow_id].get("feishu_form", {})
        else:
            feishu_form = config.get("feishu_form", {})
        
        controls_cfg = feishu_form.get("controls", {})
        table_sub_cfg = feishu_form.get("table_sub_controls", {})

        form = []

        title_cfg = controls_cfg.get("title", {})
        if title_cfg.get("feishu_id"):
            form.append({
                "id": title_cfg["feishu_id"],
                "type": "input",
                "value": title
            })

        attach_cfg = controls_cfg.get("attachments", {})
        if attach_cfg.get("feishu_id") and file_codes:
            form.append({
                "id": attach_cfg["feishu_id"],
                "type": "attachmentV2",
                "value": file_codes
            })

        table_cfg = controls_cfg.get("table", {})
        if table_cfg.get("feishu_id") and parsed_list:
            table_rows = []
            for item in parsed_list:
                row = []
                for key, sub_cfg in table_sub_cfg.items():
                    feishu_id = sub_cfg.get("feishu_id")
                    if not feishu_id:
                        continue
                    val = report_value(item, key)
                    feishu_type = sub_cfg.get("feishu_type", "input")
                    if feishu_type in ("number", "amount"):
                        val = str(float(val)) if val != "" else "0"
                    else:
                        val = str(val)
                    row.append({
                        "id": feishu_id,
                        "type": feishu_type,
                        "value": val
                    })
                table_rows.append(row)

            form.append({
                "id": table_cfg["feishu_id"],
                "type": "fieldList",
                "value": table_rows
            })

        remark_cfg = controls_cfg.get("remark", {})
        if remark_cfg.get("feishu_id"):
            form.append({
                "id": remark_cfg["feishu_id"],
                "type": remark_cfg.get("feishu_type", "input"),
                "value": remark
            })

        return json.dumps(form, ensure_ascii=False)

    def create_approval_instance(self, open_id, department_id, form_json, approval_code):
        """
        创建飞书审批实例

        返回: instance_code (字符串) 或 None（失败时）
        """
        body_builder = InstanceCreate.builder() \
            .approval_code(approval_code) \
            .open_id(open_id)
        if department_id:
            body_builder = body_builder.department_id(department_id)
        body = body_builder \
            .form(form_json) \
            .uuid(str(uuid.uuid4())) \
            .build()

        logger.info("create_approval_instance: open_id=%s, dept_id=%s",
                    open_id, department_id or "(none)")
        request = CreateInstanceRequest.builder() \
            .request_body(body) \
            .build()
        response = self.client.approval.v4.instance.create(request)

        if not response.success():
            logger.error("create instance failed: code=%s, msg=%s, log_id=%s",
                         response.code, response.msg, response.get_log_id())
            return None

        instance_code = response.data.instance_code
        logger.info("create instance success: instance_code=%s", instance_code)
        return instance_code


def _extract_year_month(text, current_year=None):
    """
    从一段文本里抽取「YYYY年MM月」并归一化为 4位年+2位月 字符串。

    支持的形态（按从严到宽顺序）：
      1) 4位年+1或2位月，连体：  2026年5月  / 2026年05月
      2) 2位年+1或2位月，连体：  26年5月
      3) 分离形态：先找最右一个「YYYY年」或「YY年」，再在其后找最近的「N月」
         例：「...2026年派遣员工5月工资明细表」

    2 位年归一化规则：>= (current_year-50) 的两位数算 21 世纪，否则算 20 世纪。
    匹配不到返回 ""。
    """
    if not text:
        return ""
    if current_year is None:
        current_year = datetime.now().year

    def normalize(y, mo):
        y = int(y); mo = int(mo)
        if y < 100:
            # 2 位年补全：在 [current-50, current+49] 范围里选
            century_base = (current_year // 100) * 100  # 2000
            cand_new = century_base + y                 # 2026
            cand_old = cand_new - 100                   # 1926
            # 选离当前年最近、且距离 < 50 的那个
            if abs(cand_new - current_year) < 50:
                y = cand_new
            else:
                y = cand_old
        if not (1 <= mo <= 12):
            return ""
        return f"{y:04d}年{mo:02d}月"

    # 规则 1：4 位年连体
    m = re.search(r"(\d{4})年(\d{1,2})月", text)
    if m:
        out = normalize(m.group(1), m.group(2))
        if out:
            return out

    # 规则 2：2 位年连体（注意要求年前面不是数字，避免吃掉 4 位年的尾巴）
    m = re.search(r"(?<!\d)(\d{2})年(\d{1,2})月", text)
    if m:
        out = normalize(m.group(1), m.group(2))
        if out:
            return out

    # 规则 3：分离形态——先找最后一个 N年，再在其后找 N月
    year_match = None
    for ym in re.finditer(r"(?<!\d)(\d{4}|\d{2})年", text):
        year_match = ym
    if year_match:
        tail = text[year_match.end():]
        mo_match = re.search(r"(\d{1,2})月", tail)
        if mo_match:
            out = normalize(year_match.group(1), mo_match.group(1))
            if out:
                return out

    # 规则 4：点分格式 YYYY.M / YYYY.MM（如文件名 "2026.10工资表"）
    m = re.search(r"(?<!\d)(\d{4})[.．](\d{1,2})(?!\d)", text)
    if m:
        out = normalize(m.group(1), m.group(2))
        if out:
            return out
    return ""


_SUMMARY_MARKER_SYNONYMS = ("合计", "总计", "汇总")


def _summary_marker_candidates(cfg_value):
    """合计行标记候选列表：兼容 str/list 配置，并补充常见同义写法（总计/汇总）。

    配置里的 summary_row_marker 保持首位（用户显式指定优先），
    同义词只作兜底，保证「总计」「汇总」等其他常见表尾写法也能识别。
    """
    if isinstance(cfg_value, (list, tuple)):
        base = [re.sub(r"\s+", "", str(m)) for m in cfg_value]
    else:
        base = [re.sub(r"\s+", "", str(cfg_value or ""))]
    candidates = []
    for m in base:
        if m and m not in candidates:
            candidates.append(m)
    for syn in _SUMMARY_MARKER_SYNONYMS:
        if syn not in candidates:
            candidates.append(syn)
    return candidates


def _match_summary_label(cell_value, candidates, exact_only=False):
    """判断单元格文本是否为合计行标签。

    先精确相等（最可靠）；exact_only=False 时再退回包含匹配（双向），
    兼容「合计（元）」「本月总计」等带前后缀的写法。
    """
    if cell_value is None:
        return False
    # 去掉全部空白，容忍 "合 计" / " 合计 " 等写法
    text = re.sub(r"\s+", "", str(cell_value))
    if not text:
        return False
    for m in candidates:
        if text == m:
            return True
    if exact_only:
        return False
    return any(m and (m in text or text in m) for m in candidates)


def parse_excel(file_bytes, filename, sheet_name=None):
    """
    Extract payroll data from Excel bytes.
    Returns dict with report_name, unit_name, year_month,
    transfer_total, deduction_total, net_total, tax_and_others.

    sheet_name: 多 sheet 拆分场景下从原文件按名解析指定 sheet（取缓存值）；
    缺省解析活动 sheet。
    """
    # 按内容嗅探格式：PK 开头是 .xlsx 系（zip），否则按 .xls（OLE2）处理。
    # 拆分场景下 filename 可能已是 .xlsx，但传入字节是原 .xls，
    # 所以不能只看文件名扩展。
    if file_bytes[:2] == b"PK":
        wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    else:
        import xlrd
        wb = xlrd.open_workbook(file_contents=file_bytes)
        if sheet_name:
            try:
                ws = wb.sheet_by_name(sheet_name)
            except Exception:
                ws = wb.sheet_by_index(0)
        else:
            ws = wb.sheet_by_index(0)
        rows = [ws.row_values(r) for r in range(ws.nrows)]
    if not rows:
        return None

    excel_cfg = CONFIG.get("excel", DEFAULT_CONFIG["excel"])
    default_excel = DEFAULT_CONFIG["excel"]
    title_row_idx = int(excel_cfg.get("title_row", default_excel["title_row"])) - 1
    unit_name_row_cfg = int(excel_cfg.get("unit_name_row", default_excel["unit_name_row"]))
    header_start_idx = int(excel_cfg.get("header_start_row", default_excel["header_start_row"])) - 1
    header_row_count = int(excel_cfg.get("header_row_count", default_excel["header_row_count"]))

    # Title row: report name (first non-empty cell)
    report_name = ""
    if 0 <= title_row_idx < len(rows):
        for cell in rows[title_row_idx]:
            if cell is not None and str(cell).strip():
                report_name = str(cell).strip()
                break

    patterns = excel_cfg.get("unit_name_patterns", default_excel["unit_name_patterns"])
    title_patterns = excel_cfg.get("title_unit_patterns", default_excel["title_unit_patterns"])
    title_suffixes = excel_cfg.get("title_unit_suffixes", default_excel["title_unit_suffixes"])
    title_allowed = excel_cfg.get("title_unit_allowed_chars", default_excel["title_unit_allowed_chars"])

    # Unit name: from unit_name_row if configured, else extract from title row
    unit_name = ""
    if unit_name_row_cfg > 0:
        unit_row_idx = unit_name_row_cfg - 1
        if 0 <= unit_row_idx < len(rows):
            row_text = " ".join(
                str(cell).strip() for cell in rows[unit_row_idx] if cell is not None
            )
            matched = False
            for pattern in patterns:
                m = re.search(pattern, row_text)
                if m:
                    unit_name = m.group(1).strip()
                    matched = True
                    break
            if not matched:
                # Fallback: use first non-empty cell in that row
                for cell in rows[unit_row_idx]:
                    if cell is not None and str(cell).strip():
                        val = str(cell).strip()
                        if "名称" in val or "单位" in val:
                            unit_name = val.replace("单位", "").replace("名称", "").replace("：", "").replace(":", "").strip()
                            break
    else:
        # No dedicated unit row → extract from title row
        # 1) 高级用户可通过 title_unit_patterns 提供自定义正则（取第一个命中的 group 1）
        if title_patterns:
            for pattern in title_patterns:
                try:
                    m = re.search(pattern, report_name)
                except re.error:
                    continue
                if m and m.lastindex:
                    unit_name = m.group(1).strip()
                    break
        # 2) 否则用「后缀枚举 + 向左贪婪扩展 + 取最长」算法
        if not unit_name and title_suffixes:
            try:
                allowed_re = re.compile(title_allowed)
            except re.error:
                allowed_re = None
            if allowed_re is not None:
                candidates = []
                for suf in title_suffixes:
                    for m in re.finditer(re.escape(suf), report_name):
                        start = m.start()
                        while start > 0 and allowed_re.fullmatch(report_name[start - 1]):
                            start -= 1
                        cand = report_name[start : m.end()].strip()
                        if cand:
                            candidates.append(cand)
                if candidates:
                    unit_name = max(candidates, key=len)

    # Year month: 优先取标题（审计权威来源），文件名作为兜底
    # 同时单独保留两路结果，供 UI 做「标题 vs 文件名」一致性提醒
    year_month_from_title = _extract_year_month(report_name)
    year_month_from_filename = _extract_year_month(filename)
    year_month = year_month_from_title or year_month_from_filename

    summary_marker = excel_cfg.get("summary_row_marker", default_excel["summary_row_marker"])
    # 合计行识别：配置标记 + 常见同义写法（总计/汇总）。
    # 两轮扫描——先精确相等（最可靠），全部未命中再退回包含匹配；
    # 且只扫表头之后的行，避免标题/单位行里偶发的同字样误命中。
    marker_candidates = _summary_marker_candidates(summary_marker)
    header_end_probe = header_start_idx + header_row_count
    summary_row = None
    summary_row_idx = -1
    for exact_only in (True, False):
        for ridx in range(header_end_probe, len(rows)):
            row = rows[ridx]
            if row and row[0] is not None and _match_summary_label(
                row[0], marker_candidates, exact_only
            ):
                summary_row = row
                summary_row_idx = ridx
                break
        if summary_row is not None:
            break

    if summary_row is None:
        fallback = {
            "report_name": report_name,
            "unit_name": unit_name,
            "year_month": year_month,
            "year_month_from_title": year_month_from_title,
            "year_month_from_filename": year_month_from_filename,
            "transfer_total": "0.00",
            "deduction_total": "0.00",
            "net_total": "0.00",
            "tax_and_others": "0.00",
            "column_indices": {},
            "summary_row": None,
            "data_rows": [],
        }
        # 兜底也要把 excel.columns 里所有列填上 "0.00"，避免下游 KeyError
        for col_key in excel_cfg.get("columns", {}):
            fallback.setdefault(col_key, "0.00")
        fallback.setdefault("extra_summary_values", {})
        fallback.setdefault("party_a_transfer", "0.00")
        fallback.setdefault("overpayment_offset", "0.00")
        # 外包模板的额外汇总行顶层 key 兜底
        fallback.setdefault("management_fee", "0.00")
        fallback.setdefault("tax_fee", "0.00")
        fallback.setdefault("outsourcing_transfer_total", "0.00")
        fallback.setdefault("ambiguity_errors", [])
        return fallback

    # Header rows from config (1-based start, N rows)
    header_rows = rows[header_start_idx : header_start_idx + header_row_count]

    def find_col_matches(kw):
        """表头中包含 kw 的所有 (列索引, 表头文字)，按行列顺序。"""
        hits = []
        for hrow in header_rows:
            for cidx, cell in enumerate(hrow):
                if cell is None:
                    continue
                text = str(cell).strip()
                if not text:
                    continue
                if kw in text:
                    hits.append((cidx, text))
        return hits

    excel_cols = excel_cfg["columns"]

    # 通用化：把 excel.columns 里定义的每一列都找出索引，存到 column_indices
    # 按关键词顺序匹配（早出现的优先）。
    # 歧义保险：若某关键词命中多个表头列（如「实发工资1」「实发工资」都包含
    # 「实发工资」），无法可靠取数 → 记入 ambiguity_errors，该列索引置 -1，
    # 由上层报错阻断提交并提示用户修改表头，绝不静默猜列。
    column_indices = {}
    ambiguity_errors = []
    for col_key, col_def in excel_cols.items():
        keywords = col_def.get("keywords", [])
        idx = -1
        for kw in keywords:
            hits = find_col_matches(kw)
            if not hits:
                continue
            if len(hits) > 1:
                ambiguity_errors.append({
                    "column_key": col_key,
                    "label": col_def.get("label", col_key),
                    "keyword": kw,
                    "matches": [t for _, t in hits],
                })
                break  # 该列已歧义，不再尝试后续关键词
            idx = hits[0][0]
            break
        column_indices[col_key] = idx

    transfer_idx = column_indices.get("transfer_total", -1)
    deduction_idx = column_indices.get("deduction_total", -1)
    net_idx = column_indices.get("net_total", -1)

    def get_val(idx):
        if idx >= 0 and idx < len(summary_row):
            v = summary_row[idx]
            if v is None:
                return "0.00"
            try:
                return f"{float(v):.2f}"
            except (ValueError, TypeError):
                return str(v).strip() or "0.00"
        return "0.00"

    transfer_total = get_val(transfer_idx)
    deduction_total = get_val(deduction_idx)
    net_total = get_val(net_idx)

    # 把 excel.columns 里所有定义过的列，都从合计行取值，统一加到返回 dict
    # 这样 table_field 可以引用任意 excel.columns 里定义的 key（如 personal_tax, adjustment）
    column_summary_values = {}
    for col_key, cidx in column_indices.items():
        column_summary_values[col_key] = get_val(cidx)

    try:
        tax_val = float(transfer_total) - float(deduction_total) - float(net_total)
        for key in ["personal_tax", "personal_debt", "adjustment", "personal_proxy_fee", "union_fee"]:
            if key in column_summary_values:
                tax_val -= float(column_summary_values[key])
        if "pay_cash" in column_summary_values:
            tax_val += float(column_summary_values["pay_cash"])
        if abs(tax_val) < 0.005:
            tax_val = 0.0
        tax_and_others = f"{tax_val:.2f}"
    except (ValueError, TypeError):
        tax_and_others = "0.00"

    # 数据行 = 表头之后 到 合计行之前；过滤掉全空行
    header_end_idx = header_start_idx + header_row_count
    data_rows = []
    for r in rows[header_end_idx:summary_row_idx]:
        if r is None:
            continue
        if all(c is None or (isinstance(c, str) and not c.strip()) for c in r):
            continue
        data_rows.append(r)

    # 读取额外汇总行（位于合计行之后，如"溢缴款抵扣"、"甲方转款"）
    extra_summary_cfg = excel_cfg.get("extra_summary_rows", {})
    extra_summary_values = {}
    if extra_summary_cfg:
        for ridx in range(summary_row_idx + 1, len(rows)):
            row = rows[ridx]
            if not row or row[0] is None:
                continue
            first_cell = re.sub(r"\s+", "", str(row[0]))
            for row_key, row_def in extra_summary_cfg.items():
                if row_key in extra_summary_values:
                    continue  # 已匹配过，跳过
                keywords = row_def.get("keywords", [])
                for kw in keywords:
                    kw_normalized = re.sub(r"\s+", "", kw)
                    if kw_normalized in first_cell:
                        value_mode = row_def.get("value_mode")
                        if value_mode == "row_label_value":
                            # 取 row[1:] 中第一个非空单元格作为该行的金额值
                            # 注意：.xls 经 xlrd 解析时空白单元格是 '' 而非 None，
                            # 必须一并跳过，否则会取到空串并返回 0.00
                            row_value_str = "0.00"
                            for cell in row[1:]:
                                if cell is None:
                                    continue
                                if isinstance(cell, str) and not cell.strip():
                                    continue
                                try:
                                    row_value_str = f"{float(cell):.2f}"
                                except (ValueError, TypeError):
                                    row_value_str = str(cell).strip() or "0.00"
                                break
                            extra_summary_values[row_key] = {"row_value": row_value_str}
                        else:
                            row_values = {}
                            for col_key, cidx in column_indices.items():
                                if cidx >= 0 and cidx < len(row):
                                    v = row[cidx]
                                    if v is None:
                                        row_values[col_key] = "0.00"
                                    else:
                                        try:
                                            row_values[col_key] = f"{float(v):.2f}"
                                        except (ValueError, TypeError):
                                            row_values[col_key] = str(v).strip() or "0.00"
                                else:
                                    row_values[col_key] = "0.00"
                            extra_summary_values[row_key] = row_values
                        break

    result = {
        "report_name": report_name,
        "unit_name": unit_name,
        "year_month": year_month,
        "year_month_from_title": year_month_from_title,
        "year_month_from_filename": year_month_from_filename,
        "tax_and_others": tax_and_others,
        "column_indices": column_indices,
        "summary_row": summary_row,
        "data_rows": data_rows,
        "extra_summary_values": extra_summary_values,
        "ambiguity_errors": ambiguity_errors,
    }
    # 把 excel.columns 里所有列的合计值都加上（包括 transfer/deduction/net）
    # 这样 table_field 可以引用任意已配置的列
    result.update(column_summary_values)
    # 把额外汇总行的 transfer_total 值展平到顶层，方便 table_field 引用
    for row_key, row_values in extra_summary_values.items():
        if "row_value" in row_values:
            result[row_key] = row_values["row_value"]
        else:
            result[row_key] = row_values.get("transfer_total", "0.00")

    result.setdefault("management_fee", "0.00")
    result.setdefault("tax_fee", "0.00")
    result.setdefault("outsourcing_transfer_total", "0.00")

    # 智能填充缺失的额外汇总行：
    #   转款合计 = 溢缴款抵扣 + 甲方转款
    #   如果甲方转款不存在 → 甲方转款 = 转款合计 - 溢缴款抵扣(如有)
    #   如果溢缴款抵扣不存在 → 溢缴款抵扣 = 0
    transfer_total_val = result.get("transfer_total", "0.00")
    has_overpayment = "overpayment_offset" in extra_summary_values
    has_party_a = "party_a_transfer" in extra_summary_values

    if not has_party_a:
        try:
            ov = float(
                extra_summary_values.get("overpayment_offset", {}).get("transfer_total", "0.00")
                if has_overpayment else "0.00"
            )
            tt = float(transfer_total_val)
            result["party_a_transfer"] = f"{tt - ov:.2f}"
        except (ValueError, TypeError):
            result["party_a_transfer"] = transfer_total_val

    if not has_overpayment:
        result["overpayment_offset"] = "0.00"

    return result


_XLSX_CONVERT_CACHE: dict = {}  # md5(.xls字节) → LibreOffice 转换后的 .xlsx 字节


def _convert_xls_to_xlsx(file_bytes):
    """LibreOffice 无头模式把 .xls 整本转换为 .xlsx（保留格式），按内容缓存。

    Streamlit 每次控件交互都会重跑 main()，缓存避免重复转换。失败返回 None。
    """
    import hashlib
    import subprocess
    import tempfile

    key = hashlib.md5(file_bytes).hexdigest()
    if key in _XLSX_CONVERT_CACHE:
        return _XLSX_CONVERT_CACHE[key]
    with tempfile.NamedTemporaryFile(suffix=".xls", delete=False) as tmp_in:
        tmp_in.write(file_bytes)
        tmp_in_path = tmp_in.name
    out_dir = tempfile.mkdtemp()
    converted = None
    try:
        result = subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "xlsx",
             "--outdir", out_dir, tmp_in_path],
            capture_output=True, timeout=120,
        )
        if result.returncode == 0:
            out_path = os.path.join(
                out_dir,
                os.path.splitext(os.path.basename(tmp_in_path))[0] + ".xlsx",
            )
            with open(out_path, "rb") as f:
                converted = f.read()
            _XLSX_CONVERT_CACHE[key] = converted
        else:
            logger.warning(
                "LibreOffice convert failed (code=%d): %s",
                result.returncode,
                result.stderr.decode("utf-8", errors="replace"),
            )
    except Exception as e:
        logger.warning("LibreOffice convert error: %s", e)
    finally:
        os.unlink(tmp_in_path)
        import shutil
        shutil.rmtree(out_dir, ignore_errors=True)
    return converted


def split_workbook_sheets(file_bytes, filename):
    """
    多 sheet 工作簿拆分成单 sheet 文件列表，每个 sheet 一个独立 Excel。

    拆分机制（保格式）：加载整本原 workbook（保留公式与全部样式），删除其余
    sheet 后保存 —— 合并单元格、隐藏列/行、列宽、边框、冻结窗格等原样保留，
    不会逐格重建导致格式丢失。
    - .xlsx：openpyxl 直接提取
    - .xls：先 LibreOffice 整本转为 .xlsx（按内容缓存）再提取；
      LibreOffice 不可用时退回 xlrd 值重建（无格式，仅保证可用）
    - 只有 1 个有效工资表 sheet 时原样返回（不重写，保留原文件字节）
    - 跳过隐藏 sheet 和全空 sheet；只拆首列含合计行标记的工资表 sheet
    - 可通过 config excel.split_multi_sheet=false 关闭拆分

    返回: [{"filename", "file_bytes", "sheet_name"}, ...]，顺序与原工作簿一致。
    sheet_name 供 parse_excel 从原文件按名取缓存值；单 sheet 透传时为 None。
    """
    passthrough = [{"filename": filename, "file_bytes": file_bytes, "sheet_name": None}]
    if not CONFIG.get("excel", {}).get("split_multi_sheet", True):
        return passthrough

    name_lower = filename.lower()
    is_xls = name_lower.endswith(".xls") and not name_lower.endswith(".xlsx")
    stem = re.sub(r"\.(xlsx|xls)$", "", filename, flags=re.IGNORECASE) or filename

    # 工资表特征：首列出现配置的合计行标记（与 parse_excel 同样的匹配规则，
    # 含「总计/汇总」等同义写法与包含匹配兜底）。
    # 多 sheet 拆分时只拆「像工资表」的 sheet，避免把说明页/汇总页当数据表拆出去。
    excel_cfg = CONFIG.get("excel", DEFAULT_CONFIG["excel"])
    marker_candidates = _summary_marker_candidates(
        excel_cfg.get("summary_row_marker", DEFAULT_CONFIG["excel"]["summary_row_marker"])
    )

    def _is_payroll_sheet(first_col_values):
        for v in first_col_values:
            if v is None:
                continue
            if _match_summary_label(v, marker_candidates):
                return True
        return False

    def _safe_name(sheet_title):
        cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(sheet_title)).strip("_")
        return cleaned or "sheet"

    def _keep_one_sheet(wb_bytes, sname, sidx=0):
        """加载整本 workbook（保留公式与样式），只保留指定 sheet，返回字节流。"""
        wb = openpyxl.load_workbook(BytesIO(wb_bytes))
        keep = None
        if sname:
            for ws in wb.worksheets:
                if ws.title == sname:
                    keep = ws
                    break
        if keep is None:
            idx = sidx if sidx < len(wb.worksheets) else 0
            keep = wb.worksheets[idx]
        for ws in list(wb.worksheets):
            if ws is not keep:
                wb.remove(ws)
        wb.active = 0
        buf = BytesIO()
        wb.save(buf)
        return buf.getvalue()

    # —— 目标 sheet 检测（可见、非空、像工资表）——
    targets = []  # [(sheet_name, sheet_index)]
    if is_xls:
        import xlrd
        wb = xlrd.open_workbook(file_contents=file_bytes)
        for si in range(wb.nsheets):
            sh = wb.sheet_by_index(si)
            if sh.nrows == 0 or sh.ncols == 0:
                continue
            if not any(
                str(sh.cell_value(r, c)).strip()
                for r in range(sh.nrows)
                for c in range(sh.ncols)
            ):
                continue
            if _is_payroll_sheet(sh.col_values(0)):
                targets.append((sh.name, si))
    else:
        wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        for si, ws in enumerate(wb.worksheets):
            if ws.sheet_state != "visible":
                continue
            if not any(
                cell.value is not None and str(cell.value).strip()
                for row in ws.iter_rows()
                for cell in row
            ):
                continue
            if _is_payroll_sheet(row[0] for row in ws.iter_rows(values_only=True)):
                targets.append((ws.title, si))

    if len(targets) <= 1:
        # 只有一个（或零个）像工资表的 sheet → 整体不拆分，保持原文件
        return passthrough

    items = []
    if is_xls:
        # LibreOffice 整本转 .xlsx（保格式），再逐 sheet 提取
        converted = _convert_xls_to_xlsx(file_bytes)
        if converted:
            for sname, sidx in targets:
                items.append({
                    "filename": f"{stem}_{_safe_name(sname)}.xlsx",
                    "file_bytes": _keep_one_sheet(converted, sname, sidx),
                    "sheet_name": sname,
                })
            return items
        # 兜底：LibreOffice 不可用 → xlrd 值重建（无格式，仅保证可用）
        logger.info("LibreOffice unavailable, falling back to value-only .xls split")
        import xlrd
        wb = xlrd.open_workbook(file_contents=file_bytes)
        for sname, sidx in targets:
            sh = wb.sheet_by_index(sidx)
            out_wb = openpyxl.Workbook()
            out_ws = out_wb.active
            out_ws.title = str(sh.name)[:31]
            for r in range(sh.nrows):
                for c in range(sh.ncols):
                    v = sh.cell_value(r, c)
                    if v is None or v == "":
                        continue
                    # 日期型单元格转 datetime，避免写进 .xlsx 后变成数字序列
                    if sh.cell_type(r, c) == xlrd.XL_CELL_DATE:
                        try:
                            v = xlrd.xldate_as_datetime(v, wb.datemode)
                        except Exception:
                            pass
                    out_ws.cell(row=r + 1, column=c + 1, value=v)
            buf = BytesIO()
            out_wb.save(buf)
            items.append({
                "filename": f"{stem}_{_safe_name(sh.name)}.xlsx",
                "file_bytes": buf.getvalue(),
                "sheet_name": sh.name,
            })
        return items

    for sname, sidx in targets:
        items.append({
            "filename": f"{stem}_{_safe_name(sname)}.xlsx",
            "file_bytes": _keep_one_sheet(file_bytes, sname, sidx),
            "sheet_name": sname,
        })
    return items


def report_value(item, key):
    """
    上报/展示层取值（数据预览、汇总表、飞书表单统一走这里）。

    业务规则：保险个人没有独立的飞书表列，上报时其金额合并计入
    「个人其他调整」(adjustment)。校验层仍用原始 adjustment 与
    personal_insurance 分别参与公式，避免重复计数。
    """
    val = item.get(key, "")
    if key == "adjustment":
        try:
            merged = float(val or 0) + float(item.get("personal_insurance", 0) or 0)
            return f"{merged:.2f}"
        except (ValueError, TypeError):
            return val
    return val


def _to_money(v):
    """把单元格值转成 round 到 2 位小数的 float；None/空/非数 → 0.0。"""
    if v is None:
        return 0.0
    if isinstance(v, str):
        s = v.strip()
        if not s:
            return 0.0
        try:
            return round(float(s), 2)
        except ValueError:
            return 0.0
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return 0.0


def _row_label(row, default_label):
    """数据行标识：序号+姓名 → 'row 8 张吉'；否则只用 default_label。"""
    if not row:
        return default_label
    first = row[0]
    name = row[1] if len(row) > 1 else None
    if isinstance(first, (int, float)) and name and str(name).strip():
        return f"{default_label} {str(name).strip()}"
    return default_label


def get_validation_rules(validation_cfg, rule_set_name=None):
    """
    根据规则集名称获取验证规则配置。

    如果 rule_set_name 为 None 或 'default'：
      1) 当 validation_cfg 中有 rule_sets.default 时，返回该规则集配置
      2) 否则从顶级字段返回（向后兼容）
    如果指定规则集不存在，回退到 default 规则集或顶级字段并打 warning。
    返回 dict，包含 column_sum_checks / row_formulas / extra_summary_checks
    / cross_row_formulas / percent_checks / row_consistency_checks。
    """
    if rule_set_name is None or rule_set_name == "default":
        rule_sets = validation_cfg.get("rule_sets", {}) or {}
        if "default" in rule_sets:
            rules = rule_sets["default"]
            return {
                "column_sum_checks": rules.get("column_sum_checks", validation_cfg.get("column_sum_checks", [])),
                "row_formulas": rules.get("row_formulas", validation_cfg.get("row_formulas", [])),
                "extra_summary_checks": rules.get("extra_summary_checks", validation_cfg.get("extra_summary_checks", [])),
                "cross_row_formulas": rules.get("cross_row_formulas", validation_cfg.get("cross_row_formulas", [])),
                "percent_checks": rules.get("percent_checks", validation_cfg.get("percent_checks", [])),
                "row_consistency_checks": rules.get("row_consistency_checks", validation_cfg.get("row_consistency_checks", [])),
            }
        return {
            "column_sum_checks": validation_cfg.get("column_sum_checks", []),
            "row_formulas": validation_cfg.get("row_formulas", []),
            "extra_summary_checks": validation_cfg.get("extra_summary_checks", []),
            "cross_row_formulas": validation_cfg.get("cross_row_formulas", []),
            "percent_checks": validation_cfg.get("percent_checks", []),
            "row_consistency_checks": validation_cfg.get("row_consistency_checks", []),
        }

    rule_sets = validation_cfg.get("rule_sets", {}) or {}
    rs = rule_sets.get(rule_set_name)
    if rs is not None:
        return {
            "column_sum_checks": rs.get("column_sum_checks", []),
            "row_formulas": rs.get("row_formulas", []),
            "extra_summary_checks": rs.get("extra_summary_checks", []),
            "cross_row_formulas": rs.get("cross_row_formulas", []),
            "percent_checks": rs.get("percent_checks", []),
            "row_consistency_checks": rs.get("row_consistency_checks", []),
        }

    logger.warning("Rule set '%s' not found, falling back to default config", rule_set_name)
    return get_validation_rules(validation_cfg, "default")


def detect_rule_set(parsed_data, validation_cfg):
    """
    根据解析后的数据自动匹配最合适的验证规则集。
    基于标题关键词、单位名称关键词和表头列关键词进行评分匹配。
    返回规则集名称字符串（如 "default"、"template_a" 等）。
    """
    auto_detect = validation_cfg.get("auto_detect", {})
    if not auto_detect.get("enabled", True):
        return "default"

    rule_sets = validation_cfg.get("rule_sets", {}) or {}
    if not rule_sets:
        return "default"

    report_name = (parsed_data.get("report_name", "") or "").lower()
    unit_name = (parsed_data.get("unit_name", "") or "").lower()
    col_indices = parsed_data.get("column_indices", {})

    scores = {}
    for rs_id, rs_def in rule_sets.items():
        score = 0
        detect = rs_def.get("detect", {})
        for kw in detect.get("title_keywords", []):
            if kw.lower() in report_name:
                score += 1
        for kw in detect.get("unit_keywords", []):
            if kw.lower() in unit_name:
                score += 1
        for kw in detect.get("header_keywords", []):
            if any(kw.lower() in col_key.lower() for col_key in col_indices.keys()):
                score += 1
        scores[rs_id] = score

    if not scores or max(scores.values()) == 0:
        return "default"
    return max(scores, key=scores.get)


def detect_batch_flow(parsed_list, flows_cfg):
    """
    检测一批文件属于哪个审批流。

    返回 (flow_id, error_message):
    - 全部文件匹配同一 flow → (flow_id, None)
    - 混合批次 → (None, "检测到不同模板族混传...")
    - 无匹配 → ("manual", None) 向后兼容
    - flows_cfg 为空 → ("manual", None)
    """
    if not flows_cfg:
        return ("manual", None)
    
    if not parsed_list:
        return ("manual", None)
    
    flow_counts = {}
    
    for parsed in parsed_list:
        if not parsed:
            continue
        
        report_name = (parsed.get("report_name", "") or "").lower()
        col_indices = parsed.get("column_indices", {})
        extra_summary_values = parsed.get("extra_summary_values", {})
        
        scores = {}
        for flow_id, flow_def in flows_cfg.items():
            score = 0
            detect = flow_def.get("detect", {})
            
            for kw in detect.get("title_keywords", []):
                if kw.lower() in report_name:
                    score += 1
            
            for key in detect.get("header_keywords", []):
                if col_indices.get(key, -1) >= 0:
                    score += 1
            
            for key in detect.get("extra_row_keywords", []):
                if key in extra_summary_values or key in parsed:
                    score += 1
            
            if score > 0:
                scores[flow_id] = score
        
        if not scores:
            matched_flow = "manual"
        else:
            max_score = max(scores.values())
            candidates = [fid for fid, s in scores.items() if s == max_score]
            if len(candidates) > 1 and "manual" in candidates:
                matched_flow = "manual"
            else:
                matched_flow = candidates[0]
        
        flow_counts[matched_flow] = flow_counts.get(matched_flow, 0) + 1
    
    if len(flow_counts) == 0:
        return ("manual", None)
    
    if len(flow_counts) == 1:
        flow_id = list(flow_counts.keys())[0]
        return (flow_id, None)
    
    counts_str = " / ".join(f"{flows_cfg.get(fid, {}).get('name', fid)} {cnt} 张" for fid, cnt in flow_counts.items())
    error_msg = f"检测到不同模板族混传（{counts_str}），请分两次提交"
    return (None, error_msg)


def get_rule_set_options(validation_cfg):
    """返回 [(id, display_name), ...] 列表用于 Streamlit selectbox。"""
    options = [("default", "通用规则（默认）")]
    rule_sets = validation_cfg.get("rule_sets", {}) or {}
    for rs_id, rs in rule_sets.items():
        options.append((rs_id, rs.get("name", rs_id)))
    return options


def format_rule_set_info(validation_cfg, rs_id):
    """返回规则集的描述 Markdown 字符串，用于 UI 展示。"""
    rule_sets = validation_cfg.get("rule_sets", {}) or {}
    rs = rule_sets.get(rs_id)
    if rs and rs.get("description"):
        return rs["description"]
    return ""


def get_available_rule_sets(validation_cfg):
    """返回所有可用规则集的列表，每项含 id / name / description。"""
    result = [{"id": "default", "name": "通用规则（默认）", "description": ""}]
    rule_sets = validation_cfg.get("rule_sets", {}) or {}
    for rs_id, rs in rule_sets.items():
        result.append({
            "id": rs_id,
            "name": rs.get("name", rs_id),
            "description": rs.get("description", ""),
        })
    return result


def validate_payroll(parsed, validation_cfg, excel_cols, rule_set_name=None):
    """
    校验解析后的工资表数据，返回结构化结果。
    parsed: parse_excel 的返回值（必须含 column_indices/summary_row/data_rows）
    validation_cfg: CONFIG['validation']
    excel_cols: CONFIG['excel']['columns']
    rule_set_name: 可选，用于选择验证规则集

    校验类型：
      column_sum:           sum(数据列) == 合计行该列
      row_formula_summary:  合计行 lhs == sum(rhs_plus) - sum(rhs_minus)
      row_formula_rows:     每个数据行同公式
    """
    rules = get_validation_rules(validation_cfg, rule_set_name)
    tolerance = float(validation_cfg.get("tolerance", 0.0))
    column_indices = parsed.get("column_indices", {})
    summary_row = parsed.get("summary_row")
    data_rows = parsed.get("data_rows", [])

    checks = []

    def col_label(key):
        if key in excel_cols and excel_cols[key].get("label"):
            return excel_cols[key]["label"]
        return key

    def col_value(row, key):
        """从 row 中按 column_indices 取某 key 列的值（→ float）。"""
        idx = column_indices.get(key, -1)
        if idx < 0 or row is None or idx >= len(row):
            return 0.0
        return _to_money(row[idx])

    def require_col(key, where):
        if key not in excel_cols:
            raise ValueError(
                f"validation 配置中 {where} 引用了 '{key}'，但 excel.columns 未定义该列"
            )
        if column_indices.get(key, -1) < 0:
            # 列已声明但未在 Excel 表头中找到——这是数据/配置不匹配，不阻断校验
            # 取值会按 0 计，会触发对应的失败 issue（用户能从结果看出来）
            pass

    # === A. 纵向列加总 ===
    for spec in rules.get("column_sum_checks", []) or []:
        col_key = spec.get("column")
        if not col_key:
            continue
        # skip_if_missing: 该列在表头中不存在时跳过此校验（而非按 0 计）
        if spec.get("skip_if_missing") and column_indices.get(col_key, -1) < 0:
            continue
        require_col(col_key, "column_sum_checks")
        col_sum = sum(col_value(r, col_key) for r in data_rows)
        col_sum = round(col_sum, 2)
        summary_val = col_value(summary_row, col_key)
        diff = round(col_sum - summary_val, 2)
        passed = abs(diff) <= tolerance
        checks.append({
            "kind": "column_sum",
            "name": f"{col_label(col_key)} 列加总",
            "column_label": col_label(col_key),
            "col_sum": col_sum,
            "summary": summary_val,
            "diff": diff,
            "passed": passed,
            "detail": "" if passed else f"列加总 {col_sum:.2f} 与合计行 {summary_val:.2f} 相差 {diff:+.2f}"
        })

    # === B+C. 横向公式 ===
    for formula in rules.get("row_formulas", []) or []:
        name = formula.get("name", "<未命名公式>")
        lhs = formula.get("lhs")
        rhs_plus = formula.get("rhs_plus", []) or []
        rhs_minus = formula.get("rhs_minus", []) or []
        if not lhs:
            continue
        require_col(lhs, f"row_formulas[{name}].lhs")
        for k in rhs_plus:
            require_col(k, f"row_formulas[{name}].rhs_plus")
        for k in rhs_minus:
            require_col(k, f"row_formulas[{name}].rhs_minus")

        # skip_if_missing: 任一引用列在表头中不存在时跳过整条公式，
        # 用于只对含新增列的模板生效的公式（如实发工资 = 实发工资1 - 保险个人）
        if formula.get("skip_if_missing") and any(
            column_indices.get(k, -1) < 0
            for k in [lhs] + rhs_plus + rhs_minus
        ):
            continue

        def rhs_of(row):
            return round(
                sum(col_value(row, k) for k in rhs_plus)
                - sum(col_value(row, k) for k in rhs_minus),
                2
            )

        # skip_rows_where_zero: 指定列取值为0的数据行视为特殊情况，跳过逐行校验
        # （如食堂表中扣款合计为0、单位五险另走账的特殊员工行）
        skip_zero_col = formula.get("skip_rows_where_zero")

        def _is_special_row(r):
            return skip_zero_col and abs(col_value(r, skip_zero_col)) <= tolerance

        # B: 合计行（skip_summary_check=true 时跳过：
        #    特殊行导致合计行两侧天然不平，由列加总及其余公式兜底）
        if not formula.get("skip_summary_check"):
            L = col_value(summary_row, lhs)
            R = rhs_of(summary_row)
            diff = round(L - R, 2)
            passed = abs(diff) <= tolerance
            checks.append({
                "kind": "row_formula_summary",
                "name": f"{name} (合计行)",
                "lhs_value": L,
                "rhs_value": R,
                "diff": diff,
                "passed": passed,
                "detail": "" if passed else f"合计行 lhs={L:.2f}，rhs={R:.2f}，差 {diff:+.2f}"
            })

        # C: 每个数据行（行号按原数据行序号，保持各检查间可对照）
        failed_rows = []
        total_rows = 0
        for ridx, r in enumerate(data_rows):
            if _is_special_row(r):
                continue
            total_rows += 1
            L_r = col_value(r, lhs)
            R_r = rhs_of(r)
            d = round(L_r - R_r, 2)
            if abs(d) > tolerance:
                failed_rows.append({
                    "row_label": _row_label(r, f"第 {ridx + 1} 行"),
                    "lhs": L_r,
                    "rhs": R_r,
                    "diff": d,
                })
        passed_rows = total_rows - len(failed_rows)
        passed = len(failed_rows) == 0
        if passed:
            detail = f"{passed_rows}/{total_rows} 行通过"
        else:
            sample = "; ".join(
                f"{f['row_label']} 差 {f['diff']:+.2f}" for f in failed_rows[:3]
            )
            more = f"...（共 {len(failed_rows)} 行不通过）" if len(failed_rows) > 3 else ""
            detail = f"{passed_rows}/{total_rows} 行通过；失败例: {sample}{more}"
        skipped_special = len(data_rows) - total_rows
        if skipped_special:
            detail += f"；{skipped_special} 行按特殊情况跳过"
        checks.append({
            "kind": "row_formula_rows",
            "name": f"{name} (每行)",
            "total_rows": total_rows,
            "passed_rows": passed_rows,
            "failed_rows": failed_rows,
            "passed": passed,
            "detail": detail
        })

    # === D. 行级一致性检查 ===
    # 如：扣款合计为0的行不应出现单位缴纳五险一金——出现即说明表做错
    # （个人部分没扣、单位部分却计了成本），必须提示用户修改后才能提交。
    for spec in rules.get("row_consistency_checks", []) or []:
        name = spec.get("name", "<未命名行级一致性检查>")
        when_col = spec.get("when_column")
        then_col = spec.get("then_column")
        if not when_col or not then_col:
            continue
        # 任一引用列在表头中不存在时跳过（模板没有该列）
        if spec.get("skip_if_missing", True) and (
            column_indices.get(when_col, -1) < 0
            or column_indices.get(then_col, -1) < 0
        ):
            continue
        require_col(when_col, f"row_consistency_checks[{name}]")
        require_col(then_col, f"row_consistency_checks[{name}]")
        when_label = col_label(when_col)
        then_label = col_label(then_col)

        failed_rows = []
        for ridx, r in enumerate(data_rows):
            when_val = col_value(r, when_col)
            then_val = col_value(r, then_col)
            if abs(when_val) <= tolerance and abs(then_val) > tolerance:
                failed_rows.append({
                    "row_label": _row_label(r, f"第 {ridx + 1} 行"),
                    "when_label": when_label,
                    "when_value": when_val,
                    "then_label": then_label,
                    "then_value": then_val,
                })
        total_rows = len(data_rows)
        passed_rows = total_rows - len(failed_rows)
        passed = len(failed_rows) == 0
        if passed:
            detail = f"{passed_rows}/{total_rows} 行通过"
        else:
            sample = "; ".join(
                f"{f['row_label']}：{f['when_label']}=0 但 {f['then_label']}={f['then_value']:.2f}"
                for f in failed_rows[:3]
            )
            more = f"...（共 {len(failed_rows)} 行）" if len(failed_rows) > 3 else ""
            detail = f"{passed_rows}/{total_rows} 行通过；失败例: {sample}{more}——疑似表做错，请核对扣款合计与{then_label}"
        checks.append({
            "kind": "row_consistency",
            "name": name,
            "total_rows": total_rows,
            "passed_rows": passed_rows,
            "failed_rows": failed_rows,
            "passed": passed,
            "detail": detail,
        })

    extra_summary_values = parsed.get("extra_summary_values", {})

    def extra_row_value(row_key, col_key):
        row_data = extra_summary_values.get(row_key)
        if row_data is None:
            return None
        val = row_data.get(col_key, "0.00")
        try:
            return round(float(val), 2)
        except (ValueError, TypeError):
            return 0.0

    for check in rules.get("extra_summary_checks", []) or []:
        name = check.get("name", "<未命名校验>")
        col = check.get("column")
        lhs_row_key = check.get("lhs_row_key", "summary")
        rhs_plus = check.get("rhs_plus_row_keys", []) or []
        rhs_minus = check.get("rhs_minus_row_keys", []) or []
        if not col:
            continue

        if lhs_row_key == "summary":
            lhs_val = col_value(summary_row, col)
        else:
            lhs_val = extra_row_value(lhs_row_key, col)
            if lhs_val is None:
                continue

        rhs_plus_vals = []
        rhs_minus_vals = []
        missing_rows = []
        for rk in rhs_plus:
            v = extra_row_value(rk, col)
            if v is None:
                missing_rows.append(rk)
            else:
                rhs_plus_vals.append(v)
        for rk in rhs_minus:
            v = extra_row_value(rk, col)
            if v is None:
                missing_rows.append(rk)
            else:
                rhs_minus_vals.append(v)

        if not rhs_plus_vals and not rhs_minus_vals:
            continue

        rhs_val = round(sum(rhs_plus_vals) - sum(rhs_minus_vals), 2)
        diff = round(lhs_val - rhs_val, 2)
        passed = abs(diff) <= tolerance

        detail = ""
        if not passed:
            detail = f"lhs={lhs_val:.2f}，rhs={rhs_val:.2f}，差 {diff:+.2f}"
            if missing_rows:
                missing_labels = []
                excel_cfg = CONFIG.get("excel", {})
                extra_cfg = excel_cfg.get("extra_summary_rows", {})
                for rk in missing_rows:
                    missing_labels.append(extra_cfg.get(rk, {}).get("label", rk))
                detail += f"（{'、'.join(missing_labels)} 未找到）"

        checks.append({
            "kind": "extra_summary_check",
            "name": name,
            "lhs_value": lhs_val,
            "rhs_value": rhs_val,
            "diff": diff,
            "passed": passed,
            "detail": detail
        })

    def _resolve_ref(ref):
        """Resolve a cross-row/percent ref to float. Missing → 0.00."""
        rk = ref.get("row_key", "")
        src = ref.get("source", "")
        if rk == "summary" and src == "column":
            return col_value(summary_row, ref.get("column", ""))
        if src == "row_value":
            rd = extra_summary_values.get(rk, {})
            rv = rd.get("row_value", "0.00")
            try:
                return round(float(rv), 2)
            except (ValueError, TypeError):
                return 0.0
        return 0.0

    for formula in rules.get("cross_row_formulas", []) or []:
        name = formula.get("name", "<未命名跨行公式>")
        lhs_ref = formula.get("lhs", {})
        rhs_plus_refs = formula.get("rhs_plus", []) or []
        rhs_minus_refs = formula.get("rhs_minus", []) or []
        lhs_val = _resolve_ref(lhs_ref)
        rhs_val = round(
            sum(_resolve_ref(r) for r in rhs_plus_refs)
            - sum(_resolve_ref(r) for r in rhs_minus_refs),
            2,
        )
        diff = round(lhs_val - rhs_val, 2)
        passed = abs(diff) <= tolerance
        checks.append({
            "kind": "cross_row_formula",
            "name": name,
            "lhs_value": lhs_val,
            "rhs_value": rhs_val,
            "diff": diff,
            "passed": passed,
            "detail": "" if passed else f"lhs={lhs_val:.2f}，rhs={rhs_val:.2f}，差 {diff:+.2f}",
        })

    for pc in rules.get("percent_checks", []) or []:
        name = pc.get("name", "<未命名百分比校验>")
        target_ref = pc.get("target", {})
        base_refs = pc.get("base", []) or []
        rate = float(pc.get("rate", 0.0))
        pc_tolerance = float(pc.get("tolerance", 0.01))
        target_val = _resolve_ref(target_ref)
        base_sum = sum(_resolve_ref(r) for r in base_refs)
        expected = round(base_sum * rate, 2)
        diff = round(target_val - expected, 2)
        passed = abs(diff) <= pc_tolerance
        checks.append({
            "kind": "percent_check",
            "name": name,
            "target_value": target_val,
            "expected_value": expected,
            "rate": rate,
            "diff": diff,
            "passed": passed,
            "detail": "" if passed else f"target={target_val:.2f}，expected={expected:.2f}，差 {diff:+.2f}",
        })

    passed_count = sum(1 for c in checks if c["passed"])
    failed_count = len(checks) - passed_count
    return {
        "ok": failed_count == 0,
        "passed_count": passed_count,
        "failed_count": failed_count,
        "checks": checks,
    }


def check_signatures(file_bytes, filename, required_sigs):
    """
    Scan all cells in an Excel file for required signature keywords.

    required_sigs 支持两种格式：
      - 扁平列表 ["A", "B", "C"] → 全部必须存在（向后兼容）
      - 分组列表 [["A","B","C","D"], ["A","B","C"]] → 任一组全部匹配即通过

    Returns {"ok": bool, "found": [...], "missing": [...]}
    """
    if required_sigs and isinstance(required_sigs[0], list):
        groups = required_sigs
    else:
        groups = [required_sigs] if required_sigs else []

    filename_lower = filename.lower()
    if filename_lower.endswith('.xls') and not filename_lower.endswith('.xlsx'):
        import xlrd
        wb = xlrd.open_workbook(file_contents=file_bytes)
        ws = wb.sheet_by_index(0)
        all_text = " ".join(
            str(ws.cell_value(r, c)) for r in range(ws.nrows) for c in range(ws.ncols)
        )
    else:
        wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        ws = wb.active
        all_text = " ".join(
            str(cell.value or "") for row in ws.iter_rows() for cell in row
        )

    all_text_lower = all_text.lower()

    def kw_matches(kw):
        return any(
            alias.strip().lower() in all_text_lower
            for alias in kw.split("|")
        )

    for group in groups:
        missing_in_group = [kw for kw in group if not kw_matches(kw)]
        if not missing_in_group:
            return {"ok": True, "found": group, "missing": []}

    best = min(groups, key=lambda g: sum(1 for kw in g if not kw_matches(kw)))
    found = [kw for kw in best if kw_matches(kw)]
    missing = [kw for kw in best if not kw_matches(kw)]
    return {"ok": False, "found": found, "missing": missing}


def append_validation_sheet(file_bytes, validation_result,
                            sheet_name="验证结果",
                            source_filename=""):
    """
    在 Excel 字节流末尾追加一个 sheet，写入校验结果。原表数据不动。
    如果同名 sheet 已存在（重复处理场景），先删后建，保证幂等。
    返回新的字节流。

    注：.xls (Excel 97-2003) 格式为只读，不支持追加 sheet，
    此时返回原 bytes，由调用方提示用户。
    """
    from openpyxl.styles import PatternFill, Font, Alignment

    wb = openpyxl.load_workbook(BytesIO(file_bytes))
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    title_font = Font(bold=True, size=14)
    header_font = Font(bold=True)
    meta_font = Font(italic=True, color="666666")
    pass_fill = PatternFill("solid", fgColor="E6F4EA")  # 淡绿
    fail_fill = PatternFill("solid", fgColor="FCE8E6")  # 淡红
    header_fill = PatternFill("solid", fgColor="EFEFEF")
    center = Alignment(horizontal="center", vertical="center")

    # 标题
    ws["A1"] = "工资表校验结果"
    ws["A1"].font = title_font
    ws.merge_cells("A1:D1")
    ws["A1"].alignment = center

    # 元数据
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    passed = validation_result.get("passed_count", 0)
    failed = validation_result.get("failed_count", 0)
    meta_rows = [
        ("生成时间", now_str),
        ("源文件", source_filename or "(未提供)"),
        ("汇总", f"{passed} 项通过 / {failed} 项失败"),
    ]
    for i, (k, v) in enumerate(meta_rows, start=2):
        ws.cell(row=i, column=1, value=k).font = meta_font
        ws.cell(row=i, column=2, value=v).font = meta_font

    # 明细表头
    head_row = 2 + len(meta_rows) + 1  # 留一行空
    headers = ["校验项", "类型", "结果", "说明"]
    for cidx, h in enumerate(headers, start=1):
        c = ws.cell(row=head_row, column=cidx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center

    kind_label = {
        "column_sum": "纵向加总",
        "row_formula_summary": "横向公式",
        "row_formula_rows": "横向公式",
        "extra_summary_check": "额外汇总校验",
        "cross_row_formula": "跨行公式",
        "percent_check": "百分比校验",
        "row_consistency": "行级一致性",
    }

    # 明细行
    for i, ck in enumerate(validation_result.get("checks", []), start=head_row + 1):
        ws.cell(row=i, column=1, value=ck.get("name", ""))
        ws.cell(row=i, column=2, value=kind_label.get(ck.get("kind"), ck.get("kind", "")))
        ws.cell(row=i, column=3, value="✅ 通过" if ck.get("passed") else "❌ 失败")
        ws.cell(row=i, column=4, value=ck.get("detail", ""))
        fill = pass_fill if ck.get("passed") else fail_fill
        for cidx in range(1, 5):
            ws.cell(row=i, column=cidx).fill = fill

    # 列宽
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 60

    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def build_summary_workbook(parsed_list, validation_results, tf_columns,
                           write_back_sheet_name="验证结果",
                           signature_results=None,
                           required_signatures=None):
    """
    生成「工资发放汇总表」xlsx，包含两个 sheet：
      1) 汇总数据：每行一个附件，列同数据预览（文件名、年月、报表字段...、验证结果）
      2) 验证明细：所有附件的校验结果合并，多一列"附件名"区分

    解决两个问题：
      - .xls 附件无法在原文件内回写验证结果
      - 多附件场景下没有统一的"全局视图"
    """
    from openpyxl.styles import PatternFill, Font, Alignment

    wb = openpyxl.Workbook()

    title_font = Font(bold=True, size=14)
    header_font = Font(bold=True)
    meta_font = Font(italic=True, color="666666")
    header_fill = PatternFill("solid", fgColor="EFEFEF")
    pass_fill = PatternFill("solid", fgColor="E6F4EA")
    fail_fill = PatternFill("solid", fgColor="FCE8E6")
    center = Alignment(horizontal="center", vertical="center")
    money_font = Font(name="Consolas")

    # ===== Sheet 1: 汇总数据 =====
    ws = wb.active
    ws.title = "汇总数据"

    headers = ["文件名", "年月"] + [c["label"] for c in tf_columns] + ["验证结果"]
    ws["A1"] = "工资发放汇总数据"
    ws["A1"].font = title_font
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"].alignment = center

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws["A2"] = f"生成时间：{now_str}    附件数：{len(parsed_list)}"
    ws["A2"].font = meta_font
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))

    head_row = 4
    for cidx, h in enumerate(headers, start=1):
        c = ws.cell(row=head_row, column=cidx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center

    for i, p in enumerate(parsed_list, start=head_row + 1):
        ws.cell(row=i, column=1, value=p.get("filename", ""))
        ws.cell(row=i, column=2, value=p.get("year_month", ""))
        for cidx, col in enumerate(tf_columns, start=3):
            v = report_value(p, col["key"])
            # 金额列尝试转 float，方便 Excel 求和/排序
            if isinstance(v, str):
                try:
                    v_num = float(v)
                    cell = ws.cell(row=i, column=cidx, value=v_num)
                    cell.number_format = "#,##0.00"
                    cell.font = money_font
                except ValueError:
                    ws.cell(row=i, column=cidx, value=v)
            else:
                ws.cell(row=i, column=cidx, value=v)
        # 验证结果列
        vr = validation_results.get(p.get("filename"))
        sr = (signature_results or {}).get(p.get("filename"))
        status_parts = []
        fill = None

        if sr is not None:
            if sr["ok"]:
                status_parts.append("✅ 签名栏齐全")
            else:
                missing = "、".join(sr["missing"])
                status_parts.append(f"❌ 缺少签名栏: {missing}")
                fill = fail_fill

        if vr is None:
            if not status_parts:
                status = "未启用"
                fill = None
            else:
                status = " | ".join(status_parts)
        elif vr["ok"]:
            status_parts.append(f"✅ 数值校验全部通过 ({vr['passed_count']} 项)")
            if fill is None:
                fill = pass_fill
            status = " | ".join(status_parts)
        else:
            status_parts.append(f"⚠️ {vr['failed_count']} 项未通过 (共 {vr['passed_count']+vr['failed_count']} 项)")
            fill = fail_fill
            status = " | ".join(status_parts)
        if not status_parts and vr is None and sr is None:
            status = "未启用"
        status_cell = ws.cell(row=i, column=len(headers), value=status)
        if fill is not None:
            status_cell.fill = fill

    # 末尾追加一行"总计"，对所有金额列求和（仅数值列）
    if parsed_list:
        total_row = head_row + 1 + len(parsed_list)
        ws.cell(row=total_row, column=1, value="总计").font = header_font
        for cidx, col in enumerate(tf_columns, start=3):
            # 试求和：把每行该列取出，能转 float 的相加
            total = 0.0
            has_num = False
            for p in parsed_list:
                v = report_value(p, col["key"])
                try:
                    total += float(v)
                    has_num = True
                except (ValueError, TypeError):
                    pass
            if has_num:
                cell = ws.cell(row=total_row, column=cidx, value=round(total, 2))
                cell.number_format = "#,##0.00"
                cell.font = Font(name="Consolas", bold=True)
                cell.fill = header_fill
            else:
                ws.cell(row=total_row, column=cidx, value="").fill = header_fill
        ws.cell(row=total_row, column=2, value="").fill = header_fill  # 年月列留空
        ws.cell(row=total_row, column=1).fill = header_fill
        ws.cell(row=total_row, column=len(headers), value="").fill = header_fill

    # 列宽
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 14
    for ci in range(3, 3 + len(tf_columns)):
        ws.column_dimensions[ws.cell(row=head_row, column=ci).column_letter].width = 22
    ws.column_dimensions[ws.cell(row=head_row, column=len(headers)).column_letter].width = 36

    # ===== Sheet 2: 验证明细 =====
    ws2 = wb.create_sheet("验证明细")
    ws2["A1"] = "各附件验证明细"
    ws2["A1"].font = title_font
    ws2.merge_cells("A1:E1")
    ws2["A1"].alignment = center

    detail_headers = ["附件名", "校验项", "类型", "结果", "说明"]
    for cidx, h in enumerate(detail_headers, start=1):
        c = ws2.cell(row=3, column=cidx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center

    kind_label = {
        "column_sum": "纵向加总",
        "row_formula_summary": "横向公式",
        "row_formula_rows": "横向公式",
        "signature_check": "签名栏",
        "extra_summary_check": "额外汇总校验",
        "cross_row_formula": "跨行公式",
        "percent_check": "百分比校验",
        "row_consistency": "行级一致性",
    }
    cur = 4
    for p in parsed_list:
        fn = p.get("filename", "")
        vr = validation_results.get(fn)
        sr = (signature_results or {}).get(fn)

        # 签名栏检查行（放在最前面，最重要）
        if sr is not None:
            ws2.cell(row=cur, column=1, value=fn)
            ws2.cell(row=cur, column=2, value="签名栏检查")
            ws2.cell(row=cur, column=3, value=kind_label["signature_check"])
            if sr["ok"]:
                ws2.cell(row=cur, column=4, value="✅ 通过")
                ws2.cell(row=cur, column=5, value=f"已找到: {'、'.join(sr['found'])}")
                fill = pass_fill
            else:
                ws2.cell(row=cur, column=4, value="❌ 失败")
                detail = f"缺少: {'、'.join(sr['missing'])}"
                if sr["found"]:
                    detail += f"；已找到: {'、'.join(sr['found'])}"
                ws2.cell(row=cur, column=5, value=detail)
                fill = fail_fill
            for cidx in range(1, 6):
                ws2.cell(row=cur, column=cidx).fill = fill
            cur += 1

        if vr is None:
            ws2.cell(row=cur, column=1, value=fn)
            ws2.cell(row=cur, column=2, value="(未启用校验)").fill = header_fill
            cur += 1
            continue
        for ck in vr.get("checks", []):
            ws2.cell(row=cur, column=1, value=fn)
            ws2.cell(row=cur, column=2, value=ck.get("name", ""))
            ws2.cell(row=cur, column=3, value=kind_label.get(ck.get("kind"), ck.get("kind", "")))
            ws2.cell(row=cur, column=4, value="✅ 通过" if ck.get("passed") else "❌ 失败")
            ws2.cell(row=cur, column=5, value=ck.get("detail", ""))
            fill = pass_fill if ck.get("passed") else fail_fill
            for cidx in range(1, 6):
                ws2.cell(row=cur, column=cidx).fill = fill
            cur += 1

    ws2.column_dimensions["A"].width = 32
    ws2.column_dimensions["B"].width = 38
    ws2.column_dimensions["C"].width = 12
    ws2.column_dimensions["D"].width = 10
    ws2.column_dimensions["E"].width = 60

    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def generate_title(unit_names, year_month, amounts):
    """
    unit_names: list of unit names (ordered by amount desc)
    amounts: list of transfer amounts (same order)
    year_month: "2026年03月" format
    """
    n = len(unit_names)
    if n == 0:
        return f"{year_month}工资发放请示"
    if n == 1:
        return f"{unit_names[0]}{year_month}工资发放请示"
    if n == 2:
        return f"{unit_names[0]}、{unit_names[1]}{year_month}工资发放请示"
    # 3+ units
    return f"{unit_names[0]}、{unit_names[1]}等{n}家单位{year_month}工资发放请示"


def main():
    ui_config = CONFIG.get("ui", DEFAULT_CONFIG["ui"])
    template_name = ui_config.get("template_name", "工资发放审批")
    description = ui_config.get("description", "")

    st.title(f"📋 {template_name}")
    if description:
        st.info(description)

    if "logged_in" not in st.session_state:
        st.session_state.logged_in = False
    if "open_id" not in st.session_state:
        st.session_state.open_id = ""
    if "department_id" not in st.session_state:
        st.session_state.department_id = ""
    if "user_name" not in st.session_state:
        st.session_state.user_name = ""

    client = FeishuClient()
    for _flow_id in (list(CONFIG.get("flows", {})) or ["manual"]):
        query_feishu_approval_definition(_flow_id)

    # Section 1: Phone Login
    if not st.session_state.logged_in:
        st.subheader("手机号登录")
        mobile = st.text_input("手机号", value="")
        if st.button("登录"):
            if not mobile:
                st.error("请输入手机号")
                return
            try:
                open_id = client.query_user_by_mobile(mobile)
                if not open_id:
                    st.error("手机号未找到对应用户")
                    return
                department_id, user_name = client.get_user_department(open_id)
                if not user_name:
                    logger.warning("get_user_department returned empty name for open_id=%s, dept=%s", open_id, department_id)
                else:
                    logger.info("Logged in: %s (open_id=%s)", user_name, open_id)
                st.session_state.logged_in = True
                st.session_state.open_id = open_id
                st.session_state.department_id = department_id or ""
                st.session_state.user_name = user_name or open_id
                st.success(f"登录成功：{user_name or open_id}")
                st.rerun()
            except Exception as e:
                st.error(f"登录失败：{e}")
        return

    # Section 2: File Upload
    st.subheader(f"欢迎，{st.session_state.user_name}")
    col1, col2 = st.columns([1, 1])
    with col2:
        if st.button("退出登录"):
            for key in ["logged_in", "open_id", "department_id", "user_name", "selected_rule_set"]:
                st.session_state.pop(key, None)
            st.rerun()
    uploaded_files = st.file_uploader(
        "上传工资表", type=["xlsx", "xls"], accept_multiple_files=True
    )

    if TEMPLATE_PATH.exists():
        st.download_button(
            label="📥 下载外包工资表模板",
            data=TEMPLATE_PATH.read_bytes(),
            file_name="外包人员工资发放表模板.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.caption("📄 首次使用可先下载模板，参照格式填写后再上传")

    if not uploaded_files:
        st.info("请上传一个或多个 Excel 工资表文件")
        return

    # 拆分多 sheet 工作簿 + 解析：每个 sheet 作为独立文件进入后续流程
    upload_items = []  # [{filename, file_bytes}]，提交时逐个上传
    parsed_list = []
    for upfile in uploaded_files:
        file_bytes = upfile.read()
        upfile.seek(0)
        try:
            items = split_workbook_sheets(file_bytes, upfile.name)
        except Exception as e:
            st.error(f"⚠️ {upfile.name}：拆分工作表失败：{e}，按原文件处理")
            items = [{"filename": upfile.name, "file_bytes": file_bytes}]
        if len(items) > 1:
            st.info(
                f"📎 {upfile.name} 含 {len(items)} 个工作表，已自动拆分为独立文件："
                + "、".join(it["filename"] for it in items)
            )
        upload_items.extend(items)
        for item in items:
            # 拆分场景：从原文件按 sheet 名解析（取公式缓存值），
            # 拆分出的保格式文件只作附件上传
            parsed = parse_excel(file_bytes, item["filename"], sheet_name=item["sheet_name"])
            if parsed:
                parsed_list.append({"filename": item["filename"], **parsed})

    if not parsed_list:
        st.error("未能解析任何文件，请检查格式")
        return

    # 表头歧义保险：同一关键词命中多个表头列时无法可靠取数，
    # 阻断提交并提示用户修改表头（如「实发工资1」改名「实得工资」）
    ambiguity_found = False
    for p in parsed_list:
        for amb in p.get("ambiguity_errors", []):
            ambiguity_found = True
            matches_text = "、".join(amb["matches"])
            st.error(
                f"🚫 {p['filename']}：表头中有 {len(amb['matches'])} 列都包含「{amb['keyword']}」"
                f"（{matches_text}），无法确定「{amb['label']}」取哪一列。"
                f"请修改表头列名后重新上传（例如将「实发工资1」改为「实得工资」）。"
            )

    flows_cfg = CONFIG.get("flows", {})
    detected_flow, flow_error = detect_batch_flow(parsed_list, flows_cfg)
    
    if "selected_flow" not in st.session_state:
        st.session_state.selected_flow = detected_flow if detected_flow else "manual"
    
    if flow_error:
        st.error(flow_error)
        st.session_state.flow_error = flow_error
    else:
        st.session_state.flow_error = None
    
    if flows_cfg:
        flow_options = list(flows_cfg.keys())
        flow_labels = {fid: flows_cfg[fid].get("name", fid) for fid in flow_options}
        
        current_flow = st.session_state.selected_flow
        if current_flow not in flow_options:
            current_flow = "manual" if "manual" in flow_options else flow_options[0]
        
        st.subheader("审批流选择")
        selected_flow = st.selectbox(
            "审批流",
            options=flow_options,
            format_func=lambda k: flow_labels.get(k, k),
            index=flow_options.index(current_flow),
            key="flow_selector",
        )
        st.session_state.selected_flow = selected_flow
        
        if detected_flow and detected_flow == selected_flow:
            st.success(f"检测到模板族：{flow_labels.get(detected_flow, detected_flow)}（自动）")
        elif detected_flow and detected_flow != selected_flow:
            st.info(f"已手动切换至：{flow_labels.get(selected_flow, selected_flow)}（自动检测为：{flow_labels.get(detected_flow, detected_flow)}）")
        
        if selected_flow in flows_cfg:
            flow_rule_set = flows_cfg[selected_flow].get("rule_set", "default")
            if "selected_rule_set" not in st.session_state or st.session_state.get("last_flow") != selected_flow:
                st.session_state.selected_rule_set = flow_rule_set
            st.session_state.last_flow = selected_flow

    # 标题 vs 文件名年月一致性检查（取标题为准；不一致时提醒制表人核对）
    for p in parsed_list:
        t = p.get("year_month_from_title", "")
        f = p.get("year_month_from_filename", "")
        if t and f and t != f:
            st.warning(
                f"⚠️ {p['filename']}：标题中年月「{t}」与文件名年月「{f}」不一致，"
                f"已以**标题**为准。请确认报表标题是否需要更正。"
            )
        elif not t and f:
            st.warning(
                f"⚠️ {p['filename']}：报表标题中未识别到年月，已退回使用文件名年月「{f}」。"
                f"建议在标题中明确写出年月。"
            )

    # --- 规则集选择 ---
    val_cfg = CONFIG.get("validation", DEFAULT_CONFIG["validation"])
    rule_sets = val_cfg.get("rule_sets", {}) or {}
    selected_rule_set = "default"

    if rule_sets and any(rid != "default" for rid in rule_sets):
        # 自动检测
        auto_rs = "default"
        if val_cfg.get("auto_detect", {}).get("enabled", True) and parsed_list:
            auto_rs = detect_rule_set(parsed_list[0], val_cfg)

        if "selected_rule_set" not in st.session_state:
            st.session_state.selected_rule_set = auto_rs

        all_ids = ["default"] + [rid for rid in rule_sets if rid != "default"]
        rs_labels = {"default": "通用规则（默认）"}
        for rid, rs in rule_sets.items():
            rs_labels[rid] = rs.get("name", rid)

        current_val = st.session_state.selected_rule_set
        if current_val not in all_ids:
            current_val = auto_rs
        if current_val not in all_ids:
            current_val = "default"

        st.subheader("验证规则选择")
        col_a, col_b = st.columns([3, 1])
        with col_a:
            selected_rs = st.selectbox(
                "验证规则",
                options=all_ids,
                format_func=lambda k: rs_labels.get(k, k),
                index=all_ids.index(current_val),
                key="rule_set_selector",
            )
            st.session_state.selected_rule_set = selected_rs
        with col_b:
            if auto_rs != "default":
                if auto_rs != st.session_state.selected_rule_set:
                    st.info(f"自动检测建议: {rs_labels.get(auto_rs, auto_rs)}")
                else:
                    st.success(f"已自动匹配: {rs_labels.get(auto_rs, auto_rs)}")

        if st.session_state.selected_rule_set in rule_sets:
            rs_info = rule_sets[st.session_state.selected_rule_set]
            if rs_info.get("description"):
                st.caption(f"📋 {rs_info['description']}")

        selected_rule_set = st.session_state.selected_rule_set

    # 工资表内容校验
    required_sigs = val_cfg.get("required_signatures", [])
    validation_results = {}  # {filename: validation_result}
    signature_results = {}   # {filename: signature_check_result}
    submit_blocked = False
    signature_check_blocked = False

    if required_sigs:
        for item in upload_items:
            result = check_signatures(item["file_bytes"], item["filename"], required_sigs)
            signature_results[item["filename"]] = result
            if not result["ok"]:
                signature_check_blocked = True
                missing_list = "、".join(result["missing"])
                st.error(
                    f"⚠️ {item['filename']}：缺少签名栏信息 — {missing_list}。"
                    f"请确保 Excel 文件中包含这些字段后再上传。"
                )
    if val_cfg.get("enabled"):
        excel_cols_def = CONFIG.get("excel", {}).get("columns", {})
        for p in parsed_list:
            try:
                vr = validate_payroll(p, val_cfg, excel_cols_def, rule_set_name=selected_rule_set)
            except ValueError as e:
                st.error(f"⚠️ {p['filename']} 校验配置错误：{e}")
                vr = None
                if val_cfg.get("strict"):
                    submit_blocked = True
            validation_results[p["filename"]] = vr
            if vr is not None and not vr["ok"] and val_cfg.get("strict"):
                submit_blocked = True

    # Preview table
    st.subheader("数据预览")
    preview_data = []
    
    selected_flow = st.session_state.get("selected_flow", "manual")
    flows_cfg = CONFIG.get("flows", {})
    if selected_flow in flows_cfg:
        tf_columns = flows_cfg[selected_flow].get("table_field", {}).get("columns", [])
    else:
        tf_columns = CONFIG.get("table_field", {}).get("columns", [])
    
    rs_labels = {"default": "通用规则（默认）"}
    if rule_sets:
        for rid, rs_def in rule_sets.items():
            rs_labels[rid] = rs_def.get("name", rid)
    active_rule_name = rs_labels.get(selected_rule_set, selected_rule_set)

    for p in parsed_list:
        row = {"文件名": p["filename"], "年月": p["year_month"]}
        for col in tf_columns:
            row[col["label"]] = report_value(p, col["key"])
        sig_parts = []

        sr = signature_results.get(p["filename"])
        if sr is not None:
            if sr["ok"]:
                sig_parts.append("✅ 签名栏齐全")
            else:
                sig_parts.append(f"❌ 缺少签名栏: {'、'.join(sr['missing'])}")

        if val_cfg.get("enabled"):
            vr = validation_results.get(p["filename"])
            if vr is None:
                sig_parts.append("⚠️ 配置错误")
            elif vr["ok"]:
                sig_parts.append(f"✅ 数值全部通过 ({vr['passed_count']} 项)")
            else:
                sig_parts.append(f"⚠️ {vr['failed_count']}/{vr['passed_count'] + vr['failed_count']} 项未通过")

        if sig_parts:
            row["验证结果"] = " | ".join(sig_parts)
        row["使用规则"] = active_rule_name
        preview_data.append(row)
    st.dataframe(preview_data)

    # 生成审批标题（提前到这里，汇总表文件名要从标题派生）
    # Sort by transfer_total desc
    sorted_items = sorted(
        parsed_list,
        key=lambda x: float(x["transfer_total"]) if x["transfer_total"] else 0,
        reverse=True,
    )
    # 单位名去重（保序）：多 sheet 拆分或多文件同单位时避免标题重复罗列
    unit_names = []
    for p in sorted_items:
        if p["unit_name"] not in unit_names:
            unit_names.append(p["unit_name"])
    amounts = [p["transfer_total"] for p in sorted_items]
    year_month = sorted_items[0]["year_month"] if sorted_items else ""
    title = generate_title(unit_names, year_month, amounts)

    # 生成「工资发放汇总表」xlsx：把数据预览 + 所有附件的验证明细打包成一个文件
    # 用途：(1) .xls 附件无法回写验证 sheet，靠这里集中展示；
    #      (2) 多附件场景下提供全局视图；(3) 作为额外附件随审批一起归档
    # 文件名从审批标题派生：把"工资发放请示"换成"工资发放汇总表"，与审批主题保持一致
    if "工资发放请示" in title:
        summary_filename = title.replace("工资发放请示", "工资发放汇总表") + ".xlsx"
    else:
        summary_filename = (
            f"{title}汇总表.xlsx" if title else "工资发放汇总表.xlsx"
        )
    try:
        summary_bytes = build_summary_workbook(
            parsed_list,
            validation_results,
            tf_columns,
            write_back_sheet_name=val_cfg.get("write_back_sheet_name", "验证结果"),
            signature_results=signature_results,
            required_signatures=required_sigs,
        )
        st.download_button(
            label=f"📥 下载汇总表（{summary_filename}）",
            data=summary_bytes,
            file_name=summary_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        summary_bytes = None
        st.warning(f"⚠️ 生成汇总表失败：{e}")

    # 提示：若有失败，告诉用户去看 Excel sheet
    if val_cfg.get("enabled") and any(
        vr is not None and not vr["ok"] for vr in validation_results.values()
    ):
        st.info(
            f"📋 详细校验明细已写入附件的「{val_cfg.get('write_back_sheet_name', '验证结果')}」sheet（仅 .xlsx 附件），"
            f"或参见上方汇总表的「验证明细」sheet。"
        )

    # 显示审批标题（title 已在上方汇总表前生成）
    st.text_input("审批标题（自动生成）", value=title, disabled=True)

    # Submit button
    flow_error = st.session_state.get("flow_error")
    final_blocked = submit_blocked or signature_check_blocked or bool(flow_error) or ambiguity_found
    if submit_blocked:
        st.error("⚠️ 校验未通过且当前为严格模式，请修改 Excel 后重新上传")
    if st.button("提交审批", disabled=final_blocked):
        progress_bar = st.progress(0)
        status_text = st.empty()

        try:
            open_id = st.session_state.open_id
            department_id = st.session_state.department_id

            file_codes = []
            # 总步数 = 每个附件（含多 sheet 拆分后的独立文件）+ 汇总表（如果生成成功） + 创建审批实例
            total_steps = len(upload_items) + (1 if summary_bytes else 0) + 1
            done_steps = 0
            for i, item in enumerate(upload_items):
                status_text.text(f"正在上传：{item['filename']} ...")
                file_bytes = item["file_bytes"]

                # 若启用了 write_back_sheet，把校验结果作为新 sheet 追加到 Excel 后再上传
                vr = validation_results.get(item["filename"])
                if (vr is not None
                    and val_cfg.get("enabled")
                    and val_cfg.get("write_back_sheet", True)
                    and not item["filename"].lower().endswith(".xls")):
                    file_bytes = append_validation_sheet(
                        file_bytes,
                        vr,
                        sheet_name=val_cfg.get("write_back_sheet_name", "验证结果"),
                        source_filename=item["filename"],
                    )

                import tempfile
                with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                    tmp.write(file_bytes)
                    tmp_path = tmp.name
                file_code = client.upload_file_to_feishu(tmp_path, filename=item["filename"])
                os.unlink(tmp_path)
                if file_code:
                    file_codes.append(file_code)
                done_steps += 1
                progress_bar.progress(done_steps / total_steps)

            # 把汇总表也作为额外附件上传（如果生成成功）
            if summary_bytes:
                status_text.text(f"正在上传：{summary_filename} ...")
                import tempfile
                with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                    tmp.write(summary_bytes)
                    tmp_path = tmp.name
                file_code = client.upload_file_to_feishu(tmp_path, filename=summary_filename)
                os.unlink(tmp_path)
                if file_code:
                    file_codes.append(file_code)
                done_steps += 1
                progress_bar.progress(done_steps / total_steps)

            status_text.text("正在创建审批实例...")
            selected_flow = st.session_state.get("selected_flow", "manual")
            form_json = client.build_feishu_form(parsed_list, title, file_codes, remark="", flow_id=selected_flow)
            
            flows = CONFIG.get("flows", {})
            if selected_flow in flows:
                approval_code_env = flows[selected_flow].get("approval_code_env", "FEISHU_APPROVAL_CODE")
            else:
                approval_code_env = "FEISHU_APPROVAL_CODE"
            
            approval_code = os.getenv(approval_code_env)
            if not approval_code:
                st.error(f"环境变量 {approval_code_env} 未配置，无法提交审批")
                return
            
            instance_code = client.create_approval_instance(
                open_id=open_id,
                department_id=department_id,
                form_json=form_json,
                approval_code=approval_code,
            )
            progress_bar.progress(1.0)
            status_text.empty()

            if instance_code:
                st.success(f"审批创建成功！instanceCode：{instance_code}")
            else:
                st.warning("审批创建完成，但未返回 instanceCode")
        except Exception as e:
            progress_bar.empty()
            status_text.empty()
            st.error(f"提交失败：{e}")


def query_feishu_approval_definition(flow_id="manual"):
    import lark_oapi as lark
    from lark_oapi.api.approval.v4 import GetApprovalRequest

    app_id = os.getenv("FEISHU_APP_ID")
    app_secret = os.getenv("FEISHU_APP_SECRET")
    
    config_path = os.path.join(os.path.dirname(__file__), "config.json")
    approval_code_env = "FEISHU_APPROVAL_CODE"
    if os.path.exists(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                _cfg = json.load(f)
            flows = _cfg.get("flows", {})
            if flow_id in flows:
                approval_code_env = flows[flow_id].get("approval_code_env", "FEISHU_APPROVAL_CODE")
        except (json.JSONDecodeError, IOError):
            pass
    
    approval_code = os.getenv(approval_code_env)

    if not app_id or not app_secret or not approval_code:
        print(f"Error: FEISHU_APP_ID, FEISHU_APP_SECRET, or {approval_code_env} not set")
        return None

    if os.path.exists(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                _cfg = json.load(f)
            
            flows = _cfg.get("flows", {})
            if flow_id in flows:
                _ff = flows[flow_id].get("feishu_form", {})
            else:
                _ff = _cfg.get("feishu_form", {})
            
            _ctrls = _ff.get("controls", {})
            _subs = _ff.get("table_sub_controls", {})
            _all_mapped = all(v.get("feishu_id") for v in _ctrls.values()) and \
                          all(v.get("feishu_id") for v in _subs.values())
            if _all_mapped and _ctrls and _subs:
                logger.info("All feishu controls already mapped, skipping API query")
                return None
        except (json.JSONDecodeError, IOError):
            pass

    client = lark.Client.builder().app_id(app_id).app_secret(app_secret).build()

    request = GetApprovalRequest.builder() \
        .approval_code(approval_code) \
        .locale("zh-CN") \
        .user_id_type("open_id") \
        .build()

    response = client.approval.v4.approval.get(request)
    if not response.success():
        print(f"Error: code={response.code}, msg={response.msg}")
        return None

    form_str = response.data.form
    if not form_str:
        print("Error: empty form in response")
        return None

    try:
        controls = json.loads(form_str)
    except json.JSONDecodeError as e:
        print(f"Error parsing form JSON: {e}")
        return None

    _map_feishu_controls_to_config(controls, flow_id=flow_id)

    return [
        {"id": c.get("id"), "type": c.get("type"), "name": c.get("name")}
        for c in controls if isinstance(c, dict)
    ]


def _map_feishu_controls_to_config(controls, flow_id="manual"):
    config_path = os.path.join(os.path.dirname(__file__), "config.json")
    if not os.path.exists(config_path):
        print("Warning: config.json not found, skipping mapping")
        return

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    flows = config.get("flows", {})
    if flow_id in flows:
        feishu_form = flows[flow_id].get("feishu_form", {})
    else:
        feishu_form = config.get("feishu_form", {})
    
    cfg_controls = feishu_form.get("controls", {})
    cfg_table_sub = feishu_form.get("table_sub_controls", {})

    if not cfg_controls and not cfg_table_sub:
        print("Warning: no feishu_form controls or table_sub_controls in config")
        return

    api_by_name = {}
    table_ctrl = None
    for ctrl in controls:
        if not isinstance(ctrl, dict):
            continue
        name = ctrl.get("name", "")
        ctrl_type = ctrl.get("type", "")
        if name:
            api_by_name[name] = ctrl
        if ctrl_type == "fieldList":
            table_ctrl = ctrl

    logger.debug("Available Feishu widget names: %s", list(api_by_name.keys()))
    if table_ctrl:
        logger.debug("fieldList raw keys: %s", list(table_ctrl.keys()))
        logger.debug("fieldList JSON: %s", json.dumps(table_ctrl, ensure_ascii=False)[:2000])

    unmatched = []

    # 如果配置中所有控件已有 feishu_id，跳过 API 查询
    all_mapped = all(cfg.get("feishu_id") for cfg in cfg_controls.values()) and \
                 all(cfg.get("feishu_id") for cfg in cfg_table_sub.values())
    if all_mapped:
        logger.info("All feishu controls already mapped, skipping API query")
        return

    for key, cfg in cfg_controls.items():
        hint = cfg.get("control_name_hint", "")
        if not hint or cfg.get("feishu_id"):
            continue
        matched = None
        if hint in api_by_name:
            matched = api_by_name[hint]
        else:
            for api_name, api_ctrl in api_by_name.items():
                if hint in api_name or api_name in hint:
                    matched = api_ctrl
                    break
        if matched:
            cfg["feishu_id"] = matched.get("id")
            print(f"Mapped control '{key}' -> '{matched.get('name')}' ({matched.get('id')})")
        else:
            unmatched.append((key, hint))

    if table_ctrl and cfg_table_sub:
        children = _extract_fieldlist_children(table_ctrl)
        if children:
            input_children = [c for c in children if isinstance(c, dict) and c.get("type") == "input"]
            amount_children = [c for c in children if isinstance(c, dict) and c.get("type") in ("number", "amount")]

            input_keys = [k for k, v in cfg_table_sub.items() if v.get("feishu_type") == "input"]
            for i, key in enumerate(input_keys):
                if i < len(input_children):
                    cfg_table_sub[key]["feishu_id"] = input_children[i].get("id")
                    print(
                        f"Mapped table_sub_control '{key}' -> "
                        f"'{input_children[i].get('name')}' ({input_children[i].get('id')})"
                    )
                else:
                    unmatched.append((key, f"input[{i}]"))

            amount_keys = [k for k, v in cfg_table_sub.items() if v.get("feishu_type") in ("number", "amount")]
            for i, key in enumerate(amount_keys):
                if i < len(amount_children):
                    cfg_table_sub[key]["feishu_id"] = amount_children[i].get("id")
                    print(
                        f"Mapped table_sub_control '{key}' -> "
                        f"'{amount_children[i].get('name')}' ({amount_children[i].get('id')})"
                    )
                else:
                    unmatched.append((key, f"amount[{i}]"))
        else:
            print("Warning: fieldList control found but no children extracted")
            for key in cfg_table_sub:
                unmatched.append((key, cfg_table_sub[key].get("feishu_type", "unknown")))

    if unmatched:
        print("Unmatched controls:")
        for key, hint in unmatched:
            print(f"  - {key}: {hint}")

    if flow_id == "manual":
        top_feishu_form = config.setdefault("feishu_form", {})
        top_controls = top_feishu_form.setdefault("controls", {})
        top_table_sub = top_feishu_form.setdefault("table_sub_controls", {})
        for key, cfg in cfg_controls.items():
            if cfg.get("feishu_id"):
                top_controls.setdefault(key, {})["feishu_id"] = cfg["feishu_id"]
        for key, cfg in cfg_table_sub.items():
            if cfg.get("feishu_id"):
                top_table_sub.setdefault(key, {})["feishu_id"] = cfg["feishu_id"]

    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)
    print(f"Updated {config_path} with feishu_id mappings")


def _extract_fieldlist_children(table_ctrl):
    if not isinstance(table_ctrl, dict):
        return []

    ctrl_id = table_ctrl.get("id", "?")
    logger.debug("Extracting fieldList children for control id=%s", ctrl_id)

    # Try multiple known nesting paths
    candidates: list[dict] = []

    # Path 1: widget.children (most common)
    widget = table_ctrl.get("widget")
    if isinstance(widget, dict):
        for key in ("children", "sub_components", "subControls", "sub_controls"):
            children = widget.get(key)
            if isinstance(children, list):
                candidates = children
                logger.debug("  Found %d children via widget.%s", len(candidates), key)
                break

    # Path 2: direct children
    if not candidates:
        for key in ("children", "sub_components", "subControls", "sub_controls"):
            children = table_ctrl.get(key)
            if isinstance(children, list):
                candidates = children
                logger.debug("  Found %d children via %s", len(candidates), key)
                break

    # Path 3: recursive search through all nested dict values
    if not candidates:
        def _recurse_search(obj, depth=0):
            if depth > 5:
                return
            if isinstance(obj, dict):
                for k, v in obj.items():
                    if k in ("children", "sub_components", "subControls", "sub_controls"):
                        if isinstance(v, list) and any(isinstance(c, dict) and "id" in c for c in v):
                            candidates.extend(v)
                    _recurse_search(v, depth + 1)
            elif isinstance(obj, list):
                for item in obj:
                    _recurse_search(item, depth + 1)
        _recurse_search(table_ctrl)
        if candidates:
            logger.debug("  Found %d children via recursive search", len(candidates))

    if not candidates:
        logger.warning(
            "  No children found! Raw table_ctrl keys: %s",
            list(table_ctrl.keys()),
        )

    return candidates


if __name__ == "__main__":
    main()
