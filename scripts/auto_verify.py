import argparse
import json
import os
import re
import sys
import time
from decimal import Decimal, localcontext
from pathlib import Path
from typing import Any, Callable

from openpyxl import load_workbook
from playwright.sync_api import (
    BrowserContext,
    Error as PlaywrightError,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)


HOME_URL = "https://avg.163.com/"
PROFILE_DIR = Path(__file__).with_name("pw_user_data")
PROJECT_FILE = PROFILE_DIR / "project_url.json"
MANIFEST_FILE = PROFILE_DIR / "auto_verify_manifest.json"
UI_ID_FIELD = re.compile(
    r"(?m)(?P<prefix>\buiId\s*:\s*)(?P<quote>['\"])(?P<value>[^'\"\r\n]*)(?P=quote)"
    r"(?P<suffix>[ \t]*,?)(?![ \t]*\+)"
)
JUMP_PLOT_PROPERTY = re.compile(
    r"(?P<prefix>\bac\.jump\s*\(\s*\{[^)]*?\bplot\s*:\s*)"
    r"(?P<literal>'(?:\\.|[^'\\])*'|\"(?:\\.|[^\"\\])*\")",
    re.DOTALL,
)
AC_CALL_UI = re.compile(r"\bac\.callUI\s*\(")
CASE_VARIABLE_REFERENCE = re.compile(
    r"\bac\.var\s*(?:\.\s*(?P<dot>[\w$]+)|"
    r"\[\s*(?P<quote>['\"])(?P<bracket>(?:\\.|[^\\])*?)(?P=quote)\s*\])"
)
PLACEHOLDER_MARKER = re.compile(r"(?:请)?替换为|(?:请)?替换成|实际\s*(?:UI\s*)?ID|TODO", re.IGNORECASE)
FALLBACK_UI_ID = "_j9xe5ip"
FALLBACK_PLOT_ID = "15798760"
TEST_RES_IDS = {
    "background": "$69943279",
    "character": "$180308036",
    "image": "$211308720",
    "audio": "$64746992",
}
FIXTURE_EXCLUDED_KEYWORDS = (
    "状态", "开关", "标志", "索引", "倒计时", "秒", "时间戳",
)
TEXT_VARIABLE_KEYWORDS = ("名称", "名字", "稀有度", "角色ID", "resId", "描述", "文本", "状态文本")
JS_NUMBER_PATTERN = (
    r"(?:0[xX][0-9a-fA-F](?:_?[0-9a-fA-F])*|0[bB][01](?:_?[01])*|"
    r"0[oO][0-7](?:_?[0-7])*|"
    r"(?:[0-9](?:_?[0-9])*(?:\.(?:[0-9](?:_?[0-9])*)?)?|\.[0-9](?:_?[0-9])*)"
    r"(?:[eE][+-]?[0-9](?:_?[0-9])*)?)"
)
RESOURCE_FIELD = re.compile(
    r"^(?:resid|nresid|sresid|picid|imageid|imgid|iconid|audioid|soundid|"
    r"musicid|bgmid|.*(?:resid|picid|imgid|audioid|soundid))$",
    re.IGNORECASE,
)
RESOURCE_PROPERTY = re.compile(
    r"(?<![\w$])(?P<key>[^\W\d][\w$]*|\$[\w$]*|"
    r"'(?:\\.|[^'\\\r\n])*'|\"(?:\\.|[^\"\\\r\n])*\")\s*:\s*"
    r"(?P<value>'(?:\\.|[^'\\\r\n])*'|\"(?:\\.|[^\"\\\r\n])*\"|"
    r"`(?:\\[\s\S]|[^`\\])*`|[A-Za-z_$][\w$]*|\d+)"
    r"(?=\s*[,}])"
)
NON_BLOCKING_CONSOLE_PREFIXES = ("上周排行榜数据请求出错：",)
OVERLAY_OBSERVER = r"""
(() => {
  if (window.__autoVerifyObserver) return;
  window.__autoVerifyRedErrors = [];
  const keywords = /(错误|报错|异常|失败|error|failed|exception)/i;
  const scan = () => {
    for (const element of document.querySelectorAll(
      '[role="alert"], [class*="error"], [class*="Error"], [class*="toast"], [class*="Toast"], [class*="message"]'
    )) {
      const text = (element.innerText || element.textContent || "").trim();
      if (!text || text.length > 500 || !keywords.test(text)) continue;
      const style = getComputedStyle(element);
      const rgb = style.color.match(/\d+/g);
      const red = rgb && Number(rgb[0]) > Number(rgb[1]) * 1.25 && Number(rgb[0]) > Number(rgb[2]) * 1.25;
      const errorClass = /error|fail/i.test(String(element.className));
      const visible = element.getClientRects().length > 0 && style.visibility !== "hidden";
      if (visible && (red || errorClass || element.getAttribute("role") === "alert")) {
        if (!window.__autoVerifyRedErrors.includes(text)) window.__autoVerifyRedErrors.push(text);
      }
    }
  };
  const start = () => {
    if (!document.body) return;
    scan();
    window.__autoVerifyObserver = new MutationObserver(scan);
    window.__autoVerifyObserver.observe(document.body, {
      childList: true,
      subtree: true,
      characterData: true
    });
  };
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", start, { once: true });
  } else {
    start();
  }
})();
"""


def _read_cases(
    workbook: Any,
    limit: int | None,
    start_from: str | None = None,
) -> tuple[Any, dict[str, int], list[dict[str, Any]]]:
    sheet = workbook.active
    headers = {
        cell.value: cell.column
        for cell in sheet[1]
        if isinstance(cell.value, str)
    }
    required = {"case_id", "parsed_config"}
    missing = required - headers.keys()
    if missing:
        raise ValueError(f"工作表缺少列：{', '.join(sorted(missing))}")

    cases = []
    for row_number in range(2, sheet.max_row + 1):
        raw = sheet.cell(row_number, headers["parsed_config"]).value
        if raw in (None, ""):
            config = None
            config_error = "parsed_config 为空"
        else:
            try:
                config = json.loads(raw)
            except (TypeError, json.JSONDecodeError) as exc:
                config = None
                config_error = f"parsed_config JSON 无效：{exc}"
            else:
                config_error = ""
                if not isinstance(config, dict):
                    config = None
                    config_error = "parsed_config 顶层必须是对象"
                elif not all(isinstance(config.get(key), list) for key in ("files", "variables", "arrays")):
                    config = None
                    config_error = "parsed_config 必须包含 files、variables、arrays 数组"
                elif "test_actions" in config and not isinstance(config["test_actions"], list):
                    config = None
                    config_error = "parsed_config 的 test_actions 必须是数组"
                else:
                    config.setdefault("test_actions", [])
        cases.append(
            {
                "row_number": row_number,
                "case_id": str(sheet.cell(row_number, headers["case_id"]).value or row_number - 1),
                "prompt": sheet.cell(row_number, headers.get("prompt", 0)).value
                if headers.get("prompt")
                else "",
                "fatal_errors": sheet.cell(row_number, headers["fatal_errors"]).value
                if headers.get("fatal_errors")
                else None,
                "style_warnings": sheet.cell(row_number, headers["style_warnings"]).value
                if headers.get("style_warnings")
                else None,
                "score_runnable": sheet.cell(row_number, headers["score_runnable"]).value
                if headers.get("score_runnable")
                else None,
                "score_coverage": sheet.cell(row_number, headers["score_coverage"]).value
                if headers.get("score_coverage")
                else None,
                "score_norm": sheet.cell(row_number, headers["score_norm"]).value
                if headers.get("score_norm")
                else None,
                "total_score": sheet.cell(row_number, headers["total_score"]).value
                if headers.get("total_score")
                else None,
                "editor_run_status": sheet.cell(
                    row_number,
                    headers["editor_run_status"],
                ).value
                if headers.get("editor_run_status")
                else None,
                "runtime_error_log": sheet.cell(
                    row_number,
                    headers["runtime_error_log"],
                ).value
                if headers.get("runtime_error_log")
                else None,
                "config": config,
                "config_error": config_error,
            }
        )
    if start_from is not None:
        start_index = next(
            (
                index
                for index, case in enumerate(cases)
                if case["case_id"] == start_from
            ),
            None,
        )
        if start_index is None:
            raise ValueError(f"--start-from 指定的 Case 不存在：{start_from}")
        cases = cases[start_index:]
    if limit is not None:
        if limit < 1:
            raise ValueError("--limit 必须大于 0")
        cases = cases[:limit]
    return sheet, headers, cases


def _has_findings(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        value = value.strip()
        if not value:
            return False
        try:
            value = json.loads(value)
        except json.JSONDecodeError:
            return True
    if value is None:
        return False
    if isinstance(value, (list, dict, str)):
        return bool(value)
    return bool(value)


def _js_tokens(code: str) -> list[tuple[str, str, int]]:
    tokens: list[tuple[str, str, int]] = []
    index = 0
    while index < len(code):
        char = code[index]
        if char.isspace():
            index += 1
            continue
        if code.startswith("//", index):
            end = code.find("\n", index + 2)
            index = len(code) if end < 0 else end
            continue
        if code.startswith("/*", index):
            end = code.find("*/", index + 2)
            index = len(code) if end < 0 else end + 2
            continue
        start = index
        if char in "'\"`":
            index += 1
            while index < len(code):
                if code[index] == "\\":
                    index = min(index + 2, len(code))
                elif code[index] == char:
                    index += 1
                    tokens.append(("string", code[start:index], start))
                    break
                else:
                    index += 1
            continue
        if char == "/" and (
            not tokens
            or tokens[-1][1] in {
                "=", "(", "[", "{", ":", ",", ";", "!", "?", "return", "case", "=>",
            }
        ):
            index += 1
            in_class = False
            while index < len(code) and code[index] not in "\r\n":
                if code[index] == "\\":
                    index += 2
                elif code[index] == "[":
                    in_class = True
                    index += 1
                elif code[index] == "]":
                    in_class = False
                    index += 1
                elif code[index] == "/" and not in_class:
                    index += 1
                    while index < len(code) and code[index].isalpha():
                        index += 1
                    break
                else:
                    index += 1
            continue
        if char.isdigit() or (char == "." and index + 1 < len(code) and code[index + 1].isdigit()):
            number = re.match(JS_NUMBER_PATTERN, code[index:])
            if number is not None:
                index += len(number.group())
                tokens.append(("number", number.group(), start))
                continue
        if char.isalnum() or char in "_$":
            index += 1
            while index < len(code) and (code[index].isalnum() or code[index] in "_$"):
                index += 1
            tokens.append(("word", code[start:index], start))
            continue
        operator = next(
            (op for op in ("===", "!==", "=>", "==", "!=", "<=", ">=", "+=", "-=", "--", "&&", "||", "??") if code.startswith(op, index)),
            char,
        )
        index += len(operator)
        tokens.append(("operator", operator, start))
    return tokens


def _consumable_fixture_values(files: list[dict[str, Any]]) -> dict[str, str]:
    eligible: set[str] = set()
    maxima: dict[str, Decimal] = {}
    for entry in files:
        tokens = _js_tokens(str(entry.get("code") or ""))
        in_if_condition: set[int] = set()
        for index in range(len(tokens) - 1):
            if tokens[index][1] != "if" or tokens[index + 1][1] != "(":
                continue
            depth = 1
            end = index + 2
            while end < len(tokens) and depth:
                if tokens[end][1] == "(":
                    depth += 1
                elif tokens[end][1] == ")":
                    depth -= 1
                end += 1
            if depth == 0:
                in_if_condition.update(range(index + 2, end - 1))

        for index in range(len(tokens) - 5):
            if index and tokens[index - 1][1] == ".":
                continue
            if [token[1] for token in tokens[index : index + 4]] != ["ac", ".", "var", "."]:
                continue
            name_token, operator = tokens[index + 4 : index + 6]
            name = name_token[1]
            if name_token[0] != "word" or any(word in name for word in FIXTURE_EXCLUDED_KEYWORDS):
                continue
            following = tokens[index + 6 :]
            number_index = 0
            if following and following[0][1] in ("+", "-"):
                number_index = 1
            number = None
            if len(following) > number_index and following[number_index][0] == "number":
                fragment = " ".join(
                    token[1] for token in tokens[index + 5 : index + 7 + number_index]
                )
                match = re.fullmatch(
                    r"(?:>=|>|<=|<|-=|-)\s+([+-]?)\s*(" + JS_NUMBER_PATTERN + r")",
                    fragment,
                )
                if match:
                    literal = (match.group(1) + match.group(2)).replace("_", "")
                    if re.match(r"[+-]?0[xXbBoO]", literal):
                        number = Decimal(int(literal, 0))
                    else:
                        number = Decimal(literal)
                    maxima[name] = max(maxima.get(name, Decimal(10)), number)
            threshold = number is not None and (
                operator[1] == "<"
                or (operator[1] == "<=" and index in in_if_condition and number == 0)
            )
            deduction = operator[1] in ("-=", "--") or (
                operator[1] == "="
                and len(following) >= 6
                and [token[1] for token in following[:6]] == ["ac", ".", "var", ".", name, "-"]
            )
            if threshold or deduction:
                eligible.add(name)
    values = {}
    for name in eligible:
        maximum = maxima.get(name, Decimal(10))
        if maximum.adjusted() > 308:
            raise ValueError(f"变量 {name} 的比较阈值或扣减量超出有限数值范围：{maximum}")
        with localcontext() as context:
            context.prec = max(28, len(maximum.as_tuple().digits) + 6, maximum.adjusted() + 6)
            values[name] = str(maximum + 10)
    return values


def _string_assignment_names(files: list[dict[str, Any]]) -> set[str]:
    names: set[str] = set()
    for entry in files:
        code = str(entry.get("code") or "")
        tokens = _js_tokens(code)
        for index in range(len(tokens) - 5):
            if [token[1] for token in tokens[index : index + 4]] != ["ac", ".", "var", "."]:
                continue
            name_token, assignment = tokens[index + 4 : index + 6]
            if name_token[0] != "word" or assignment[1] not in ("=", "+="):
                continue
            depth = 0
            expression: list[tuple[str, str, int]] = []
            for token in tokens[index + 6 :]:
                text = token[1]
                if depth == 0 and text in (";", ",", "}", ")", "]"):
                    break
                if expression and depth == 0:
                    between = code[expression[-1][2] + len(expression[-1][1]) : token[2]]
                    if "\n" in between and expression[-1][1] != "+" and text != "+":
                        break
                if text in ("(", "[", "{"):
                    depth += 1
                elif text in (")", "]", "}"):
                    depth -= 1
                expression.append(token)
            if not expression:
                continue
            depth = 0
            top_level: list[tuple[str, str, int]] = []
            for token in expression:
                if token[1] in ("(", "[", "{"):
                    depth += 1
                elif token[1] in (")", "]", "}"):
                    depth -= 1
                elif depth == 0:
                    top_level.append(token)
            if (
                any(token[0] == "string" for token in top_level)
                and not any(token[1] in ("==", "===", "!=", "!==", "<", ">", "?", "&&", "||", "??") for token in top_level)
                and (len(top_level) == 1 or any(token[1] == "+" for token in top_level))
            ):
                names.add(name_token[1])
    return names


def _case_id_tag(case_id: str) -> str:
    tag = re.sub(r"[^A-Za-z0-9]", "", case_id)
    if not tag:
        raise ValueError(f"case_id 无法用于资源命名：{case_id!r}")
    return tag


def _case_prefixed_script_name(case_tag: str, file_name: str) -> str:
    basename = Path(file_name).name
    if not basename:
        raise ValueError("剧情/函数文件缺少 file_name")
    prefix = f"{case_tag}_"
    return basename if basename.startswith(prefix) else f"{prefix}{basename}"


def _unique_script_file_name(
    page: Page,
    root_type: str,
    base_name: str,
    reserved_names: set[str] | None = None,
) -> str:
    if root_type != "剧情":
        raise ValueError(f"仅支持创建剧情脚本，不支持 {root_type!r}")
    page.get_by_role("tab", name="剧情").click()
    basename = Path(base_name).name
    stem, extension = os.path.splitext(basename)
    candidate = basename
    suffix = 2
    while (
        Path(candidate).stem in (reserved_names or set())
        or _matching_script_items(
            page,
            root_type,
            Path(candidate).stem,
            visible_only=False,
        )
    ):
        candidate = f"{stem}_{suffix}{extension}"
        suffix += 1
    return candidate


def _res_id_kind(code: str, match: re.Match[str], value: str) -> str:
    before = code[max(0, match.start() - 800) : match.start()]
    calls = list(re.finditer(r"\bac\.([A-Za-z_$][\w$]*)\s*\(", before))
    command = calls[-1].group(1).lower() if calls else ""
    line_start = code.rfind("\n", 0, match.start()) + 1
    line_end = code.find("\n", match.end())
    if line_end < 0:
        line_end = len(code)
    nearby = code[max(0, line_start - 160) : line_end].lower() + value.lower()
    if any(
        token in command
        for token in ("audio", "bgm", "music", "sound", "voice", "playse")
    ):
        return "audio"
    if any(
        token in nearby
        for token in ("音频", "音乐", "音效", "bgm", "audio", "sound", "voice")
    ) or re.search(r"(?<![a-z0-9])se(?![a-z0-9])", nearby):
        return "audio"
    if any(
        token in nearby
        for token in (
            "立绘",
            "角色",
            "头像",
            "avatar",
            "illu",
            "portrait",
            "figure",
            "character",
            "npc",
        )
    ):
        return "character"
    if any(
        token in command
        for token in ("background", "backdrop", "createbg", "setbg", "bgimage")
    ) or any(token in nearby for token in ("背景", "底图", "background", "backdrop")) or re.search(
        r"(?<![a-z0-9])bg(?![a-z0-9])",
        nearby,
    ):
        return "background"
    return "image"


def _replace_test_res_ids(code: str) -> str:
    ignored = bytearray(len(code))
    string_starts: set[int] = set()
    index = 0
    while index < len(code):
        start = index
        if code.startswith("//", index):
            end = code.find("\n", index + 2)
            index = len(code) if end < 0 else end
        elif code.startswith("/*", index):
            end = code.find("*/", index + 2)
            index = len(code) if end < 0 else end + 2
        elif code[index] == "/" and re.search(
            r"(?:^|[=(:,\[!&|?{};+\-*%^~<>]|\b(?:return|throw|case|yield|await))\s*$",
            code[max(0, index - 200) : index],
        ):
            end = index + 1
            in_class = False
            while end < len(code) and code[end] not in "\r\n":
                if code[end] == "\\":
                    end += 2
                elif code[end] == "[":
                    in_class = True
                    end += 1
                elif code[end] == "]":
                    in_class = False
                    end += 1
                elif code[end] == "/" and not in_class:
                    break
                else:
                    end += 1
            if end >= len(code) or code[end] != "/":
                index += 1
                continue
            index = end + 1
        elif code[index] in "'\"`":
            quote = code[index]
            if quote != "`":
                string_starts.add(index)
            index += 1
            while index < len(code):
                if code[index] == "\\":
                    index = min(index + 2, len(code))
                elif code[index] == quote:
                    index += 1
                    break
                else:
                    index += 1
        else:
            index += 1
            continue
        ignored[start:index] = b"\x01" * (index - start)

    def replace(match: re.Match[str]) -> str:
        if ignored[match.start()] and match.start() not in string_starts:
            return match.group(0)
        key = match.group("key")
        field = key[1:-1] if key.startswith(("'", '"')) else key
        is_resource_field = bool(RESOURCE_FIELD.fullmatch(field))
        value = match.group("value")
        quote = value[0] if value.startswith(("'", '"', "`")) else ""
        if quote:
            literal_value = value[1:-1]
            if quote == "`" and "${" in literal_value:
                return match.group(0)
            if re.fullmatch(r"\$?[0-9]+", literal_value):
                return match.group(0)
            if not is_resource_field and not literal_value.startswith("$"):
                return match.group(0)
            if literal_value.strip().lower() in ("", "null", "undefined"):
                return match.group(0)
            if field.lower() == "resid":
                kind = _res_id_kind(code, match, literal_value)
            else:
                hint = (field + " " + literal_value).lower()
                kind = (
                    "audio"
                    if any(token in hint for token in ("音频", "音效", "音乐", "bgm", "audio", "sound", "music"))
                    else "image"
                )
            replacement = f"{quote}{TEST_RES_IDS[kind]}{quote}"
        elif (
            is_resource_field
            and value.isupper()
            and any(token in value for token in ("RES", "RESOURCE", "ID"))
        ):
            kind = _res_id_kind(code, match, value) if field.lower() == "resid" else (
                "audio"
                if any(token in field.lower() for token in ("audio", "sound", "music", "bgm"))
                else "image"
            )
            replacement = f"'{TEST_RES_IDS[kind]}'"
        else:
            return match.group(0)
        prefix = code[match.start() : match.start("value")]
        return prefix + replacement

    return RESOURCE_PROPERTY.sub(replace, code)


def _calculate_norm_score(case: dict[str, Any]) -> int:
    if _has_findings(case.get("fatal_errors")):
        return 1
    if _has_findings(case.get("style_warnings")):
        return 2
    return 3


def _is_valid_manual_score(value: Any) -> bool:
    if isinstance(value, str):
        return value.strip() in ("1", "2", "3")
    return (
        not isinstance(value, bool)
        and isinstance(value, (int, float))
        and value in (1, 2, 3)
    )


def _is_false_positive_failure_log(value: Any) -> bool:
    lines = [line.strip() for line in str(value or "").splitlines() if line.strip()]
    if not lines:
        return False

    recognized_false_positive = False
    for line in lines:
        lowered = line.lower()
        if re.match(r"^(?:截图|screenshot)\s*[:：]", line, re.IGNORECASE):
            continue
        if lowered.startswith("pageerror:"):
            message = line.split(":", 1)[1].strip().lower()
            if message not in ("", "undefined", "<empty>"):
                return False
            recognized_false_positive = True
        elif lowered.startswith("非阻断 pageerror:"):
            message = line.split(":", 1)[1].strip().lower()
            if message in ("", "undefined", "<empty>"):
                recognized_false_positive = True
        elif "上周排行榜" in line or lowered.startswith("test_action:"):
            recognized_false_positive = True
        elif lowered.startswith("非阻断"):
            continue
        else:
            return False
    return recognized_false_positive


def _select_only_failed_cases(
    cases: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    pending = []
    skipped = 0
    for case in cases:
        if any(
            case.get(field) is not None and str(case[field]).strip()
            for field in ("score_runnable", "score_coverage", "total_score")
        ):
            skipped += 1
        else:
            pending.append(case)
    print(
        f"保留并跳过 {skipped} 条已有评分的用例，"
        f"运行 {len(pending)} 条未评分用例。",
        flush=True,
    )
    return pending


def _prompt_manual_scores(case_id: str) -> tuple[int, int]:
    while True:
        try:
            value = input(
                f"{case_id} 评分（第一位可运行性，第二位需求覆盖率，均为1-3分）："
            ).strip()
        except EOFError as exc:
            raise RuntimeError("半自动评分需要可交互的终端输入") from exc
        if re.fullmatch(r"[1-3]{2}", value):
            return int(value[0]), int(value[1])
        print("输入无效，请输入两位1-3数字，例如33、32、23或11。", flush=True)


def _save_report(workbook: Any, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_name(f".{output_path.name}.tmp")
    try:
        workbook.save(temporary_path)
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _save_json(path: Path, value: dict[str, Any]) -> None:
    temporary_path = path.with_name(f".{path.name}.tmp")
    try:
        temporary_path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _load_project_url(override: str | None) -> str | None:
    if override:
        return override
    if not PROJECT_FILE.is_file():
        return None
    value = json.loads(PROJECT_FILE.read_text(encoding="utf-8"))
    url = value.get("project_url") if isinstance(value, dict) else None
    return url if isinstance(url, str) and url.startswith("https://") else None


def _find_editor_page(context: BrowserContext) -> Page | None:
    for page in reversed(context.pages):
        try:
            if page.get_by_role("tab", name="UI界面").count() and page.get_by_role(
                "tab", name="UI界面"
            ).is_visible():
                return page
        except PlaywrightError:
            continue
    return None


def _wait_for_editor_page(context: BrowserContext, timeout_seconds: float) -> Page | None:
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        editor = _find_editor_page(context)
        if editor:
            return editor
        pages = [page for page in context.pages if not page.is_closed()]
        if pages:
            pages[0].wait_for_timeout(250)
    return None


def _open_editor(context: BrowserContext, project_url: str | None) -> tuple[Page, str]:
    page = context.pages[0] if context.pages else context.new_page()
    if project_url:
        page.goto(project_url, wait_until="domcontentloaded")
        editor = _wait_for_editor_page(context, 15)
        if editor:
            return editor, editor.url
        print(
            "Login or project selection is required. Sign in and open the blank test work, "
            "then resume in Playwright Inspector.",
            flush=True,
        )
    else:
        page.goto(HOME_URL, wait_until="domcontentloaded")
        print(
            "First run: sign in if needed, navigate to the blank test work editor, "
            "then resume in Playwright Inspector. Its URL will be saved for later runs.",
            flush=True,
        )

    if page.context.browser is not None and not page.context.browser.is_connected():
        raise RuntimeError("浏览器连接已关闭")
    page.pause()
    editor = _wait_for_editor_page(context, 10)
    if editor is None:
        raise RuntimeError("恢复后未找到编辑器的“UI界面”标签；请先打开测试作品编辑器")
    _save_json(PROJECT_FILE, {"project_url": editor.url})
    return editor, editor.url


def _attach_diagnostics(
    context: BrowserContext,
    diagnostics: dict[str, list[str]],
    phase: dict[str, Any],
    editor_page: Page,
) -> None:
    def attach(page: Page) -> None:
        def on_page_error(error: Exception) -> None:
            if phase["name"] == "preview" and page is not editor_page:
                message = str(error).strip()
                target = (
                    "non_fatal_page_errors"
                    if not message or message.lower() == "undefined"
                    else "page_errors"
                )
                diagnostics[target].append(message or "<empty>")

        def on_console(message: Any) -> None:
            if (
                phase["name"] == "preview"
                and page is not editor_page
                and message.type == "error"
                and "Permissions policy violation: unload is not allowed in this document."
                not in message.text
            ):
                target = (
                    "non_fatal_console_errors"
                    if message.text.startswith(NON_BLOCKING_CONSOLE_PREFIXES)
                    else "console_errors"
                )
                diagnostics[target].append(message.text)

        def on_dialog(dialog: Any) -> None:
            if phase["name"] == "preview" and page is not editor_page:
                diagnostics["dialogs"].append(dialog.message)
                dialog.accept()
            else:
                dialog.dismiss()

        page.on("pageerror", on_page_error)
        page.on("console", on_console)
        page.on("dialog", on_dialog)

    for existing_page in context.pages:
        attach(existing_page)
    context.on("page", attach)


def _manifest_for_project(project_url: str) -> dict[str, Any]:
    if MANIFEST_FILE.is_file():
        manifest = json.loads(MANIFEST_FILE.read_text(encoding="utf-8"))
        if not isinstance(manifest, dict):
            raise RuntimeError("pw_user_data 中的资源清单格式无效")
        if manifest.get("project_url") != project_url:
            print(
                "检测到测试作品已切换，正在为新作品初始化独立资源清单；"
                "不会删除任何作品资源。",
                flush=True,
            )
            return {"project_url": project_url, "resources": []}
        manifest.setdefault("resources", [])
        manifest.pop("legacy_cleanup_done", None)
        return manifest
    return {
        "project_url": project_url,
        "resources": [],
    }


def _tree_tab_name(resource: dict[str, Any]) -> str:
    if resource["kind"] == "ui":
        return "UI界面"
    if resource["kind"] == "variable":
        return "数据"
    return str(resource["root_type"])


def _advanced_ui_group_row(page: Page) -> Any:
    group_name = page.locator('.parent-node__name[title="高级UI界面"]')
    if group_name.count() != 1:
        raise RuntimeError("无法唯一定位“高级UI界面”目录")
    return group_name.locator("xpath=..")


def _tree_item_name(item: Any) -> str:
    value = item.get_attribute("title") or item.inner_text()
    return re.sub(r"^\s*\d+\s+", "", value.strip())


def _click_leaf_node(page: Page, item: Any, *, button: str = "left") -> None:
    try:
        page.locator(".spin-show-back:visible").first.wait_for(
            state="hidden",
            timeout=5000,
        )
    except PlaywrightTimeoutError:
        pass
    if button == "right":
        item.evaluate(
            """element => {
              const rect = element.getBoundingClientRect();
              element.dispatchEvent(new MouseEvent("contextmenu", {
                bubbles: true,
                cancelable: true,
                view: window,
                button: 2,
                buttons: 2,
                clientX: rect.left + rect.width / 2,
                clientY: rect.top + rect.height / 2
              }));
            }"""
        )
        return
    item.click(force=True, button=button)


def _matching_ui_container_items(page: Page, container_name: str) -> list[Any]:
    items = page.locator(".cmd-ui-tree__leaf-node .leaf-node__name")
    return [
        items.nth(index)
        for index in range(items.count())
        if items.nth(index).is_visible()
        and _tree_item_name(items.nth(index)) == container_name
    ]


def _expand_advanced_ui_group(page: Page) -> None:
    group_name = page.locator('.parent-node__name[title="高级UI界面"]')
    group_item = group_name.locator(
        'xpath=ancestor::li[contains(@class, "parent-node")]'
    ).first
    children = group_item.locator(":scope > ul.parent-node__overlay")
    if children.count() != 1:
        raise RuntimeError("高级 UI 目录缺少唯一的子节点列表")
    if not children.is_visible():
        expand_button = _advanced_ui_group_row(page).locator(
            "button.parent-node__bt-expand"
        )
        if expand_button.count() == 0:
            return
        if expand_button.count() != 1:
            raise RuntimeError("无法唯一定位高级 UI 目录展开按钮")
        expand_button.click()
        children.wait_for(state="visible", timeout=5000)


def _click_visible_exact_text(page: Page, text: str) -> None:
    matches = page.get_by_text(text, exact=True)
    visible = [matches.nth(index) for index in range(matches.count()) if matches.nth(index).is_visible()]
    if len(visible) != 1:
        raise RuntimeError(f"无法唯一定位可见文本 {text!r}（匹配 {len(visible)} 项）")
    visible[0].click()


def _dismiss_case_dialogs(page: Page) -> None:
    dialogs = page.locator(".na-dialog-wrap:visible, [role='dialog']:visible")
    for _ in range(10):
        if not dialogs.count():
            return
        dialog = dialogs.last
        page.keyboard.press("Escape")
        page.wait_for_timeout(200)
        if not dialog.is_visible():
            continue
        buttons = dialog.get_by_role(
            "button", name=re.compile(r"^(?:Close|Cancel|关闭|取消)$", re.IGNORECASE)
        )
        visible = [buttons.nth(index) for index in range(buttons.count()) if buttons.nth(index).is_visible()]
        if not visible:
            buttons = dialog.locator(".na-dialog-close, [aria-label='Close'], [aria-label='关闭']")
            visible = [buttons.nth(index) for index in range(buttons.count()) if buttons.nth(index).is_visible()]
        if not visible:
            wrapper = dialog.locator(
                "xpath=ancestor::*[contains(concat(' ', normalize-space(@class), ' '), ' na-dialog-wrap ')][1]"
            )
            if wrapper.count():
                buttons = wrapper.locator(".na-dialog-close, [aria-label='Close'], [aria-label='关闭']")
                visible = [
                    buttons.nth(index) for index in range(buttons.count())
                    if buttons.nth(index).is_visible()
                ]
        if not visible:
            raise RuntimeError("Case 开始前存在无法关闭的弹窗，请手动关闭后重试")
        visible[-1].click(timeout=5000)
        page.wait_for_timeout(200)
    if dialogs.count():
        raise RuntimeError("Case 开始前仍有弹窗未关闭，请手动关闭后重试")


def _open_variable_manager(page: Page) -> None:
    variable_icon = page.locator(".na-icon.na-icon_variable-hover")
    if variable_icon.count() and variable_icon.last.is_visible():
        variable_icon.last.click()
        return

    data_icon = page.locator(".na-icon.na-icon_data-hover")
    if data_icon.count() and data_icon.last.is_visible():
        data_icon.last.click()
    else:
        _click_visible_exact_text(page, "数据")
    page.wait_for_timeout(200)

    variable_icon = page.locator(".na-icon.na-icon_variable-hover")
    if variable_icon.count() and variable_icon.last.is_visible():
        variable_icon.last.click()
        return
    _click_visible_exact_text(page, "变量")


def _open_resource_section(page: Page, resource: dict[str, Any]) -> None:
    tab_name = _tree_tab_name(resource)
    tab = page.get_by_role("tab", name=tab_name)
    if tab.count():
        tab.click()
    if resource["kind"] == "ui":
        item = page.get_by_text(str(resource["name"]), exact=True)
        if item.count() and not item.last.is_visible():
            _expand_advanced_ui_group(page)
    elif resource["kind"] == "variable":
        _open_variable_manager(page)


def _track_resource(manifest: dict[str, Any], resource: dict[str, Any]) -> None:
    if resource not in manifest["resources"]:
        manifest["resources"].append(resource)
        _save_json(MANIFEST_FILE, manifest)


def _rename_item(
    page: Page,
    item: Any,
    new_name: str,
    *,
    right_click_item: bool = False,
) -> None:
    target = item if right_click_item else item.locator("xpath=..")
    target.click(button="right")
    rename_menu = page.get_by_role("listitem").filter(has_text=re.compile(r"^重命名$"))
    rename_menu.wait_for(state="visible", timeout=5000)
    rename_menu.last.click()
    textbox = page.get_by_role("textbox").last
    textbox.fill(new_name)
    textbox.press("Enter")
    if textbox.is_visible():
        textbox.press("Tab")
        textbox.wait_for(state="hidden", timeout=5000)
    page.get_by_text(new_name, exact=True).last.wait_for(state="visible", timeout=5000)


def _variable_type_trigger(form: Any) -> Any:
    labels = form.get_by_text(
        re.compile(r"^\s*\*?\s*(?:变量类型|数据类型|类型)\s*[:：]?\s*$")
    )
    visible_labels = [
        labels.nth(index) for index in range(labels.count())
        if labels.nth(index).is_visible()
    ]
    if not visible_labels:
        return None
    if len(visible_labels) != 1:
        raise RuntimeError("变量表单中无法唯一定位类型标签")

    handle = visible_labels[0].evaluate_handle(
        """label => {
          const root = label.closest("form, [role='dialog'], .na-dialog-wrap");
          const visible = element => element.getClientRects().length > 0 &&
            getComputedStyle(element).visibility !== "hidden";
          for (let row = label.parentElement; row; row = row.parentElement) {
            const controls = [...row.querySelectorAll(
              ".ant-select-selector, .na-select-selector, .na-select, .ant-select, [role='combobox']"
            )].filter(visible);
            const outer = controls.filter(control =>
              !controls.some(other => other !== control && other.contains(control))
            );
            if (outer.length === 1) return outer[0];
            if (outer.length > 1) return null;
            const defaults = [...row.querySelectorAll("button, span, div")].filter(element =>
              visible(element) && /^(数值|字符)$/.test(element.textContent.trim()) &&
              ![...element.children].some(child =>
                visible(child) && /^(数值|字符)$/.test(child.textContent.trim())
              )
            );
            if (defaults.length === 1) return defaults[0];
            if (defaults.length > 1 || row === root) return null;
          }
          return null;
        }"""
    )
    trigger = handle.as_element()
    if trigger is None:
        handle.dispose()
        raise RuntimeError("变量类型标签附近未找到唯一的下拉触发器")
    return trigger


def _choose_form_option(page: Page, form: Any, value: str) -> None:
    selects = form.locator("select")
    matching_selects = []
    for index in range(selects.count()):
        select = selects.nth(index)
        options = [text.strip() for text in select.locator("option").all_text_contents()]
        if select.is_visible() and value in options:
            matching_selects.append(select)
    if len(matching_selects) == 1:
        matching_selects[0].select_option(label=value)
        return
    if len(matching_selects) > 1:
        raise RuntimeError(f"变量表单中有多个包含选项 {value!r} 的下拉框")

    if value in ("数值", "字符"):
        groups = form.locator("[role='radiogroup'], .na-radio-group, .ant-radio-group, fieldset")
        matching_groups = []
        for index in range(groups.count()):
            group = groups.nth(index)
            if (
                group.is_visible()
                and group.get_by_text("数值", exact=True).count()
                and group.get_by_text("字符", exact=True).count()
            ):
                matching_groups.append(group)
        if len(matching_groups) == 1:
            option = matching_groups[0].get_by_text(value, exact=True)
            if option.count() != 1:
                raise RuntimeError(f"变量类型选项 {value!r} 不唯一")
            option.click()
            return
        if len(matching_groups) > 1:
            raise RuntimeError("变量表单中有多个类型选项组")

        combobox = _variable_type_trigger(form)
        if combobox is None:
            comboboxes = form.locator("[role='combobox'], .ant-select-selector, .na-select")
            visible_comboboxes = [
                comboboxes.nth(index)
                for index in range(comboboxes.count())
                if comboboxes.nth(index).is_visible()
            ]
            if len(visible_comboboxes) == 1:
                combobox = visible_comboboxes[0]
        if combobox is not None:
            combobox.click()
            menu_id = combobox.evaluate(
                """element => {
                  const control = element.matches("[aria-controls], [aria-owns]") ? element :
                    element.querySelector("[aria-controls], [aria-owns]");
                  return control && (control.getAttribute("aria-controls") || control.getAttribute("aria-owns"));
                }"""
            )
            menu_selector = "[role='listbox']:visible, .na-select-dropdown:visible, .ant-select-dropdown:visible"
            page.locator(menu_selector).first.wait_for(state="visible", timeout=5000)
            if menu_id:
                menus = page.locator(menu_selector).filter(
                    has=page.locator(f"[id={json.dumps(menu_id)}]")
                )
                direct_menu = page.locator(f"[id={json.dumps(menu_id)}]:visible")
                if not menus.count() and direct_menu.count() and direct_menu.first.get_attribute("role") == "listbox":
                    menus = direct_menu
            else:
                menus = page.locator(menu_selector)
            for index in reversed(range(menus.count())):
                menu = menus.nth(index)
                if not menu.is_visible():
                    continue
                options = menu.locator(
                    ".ant-select-item-option, .na-select-item-option, [role='option']"
                ).filter(
                    has_text=re.compile(rf"^\s*{re.escape(value)}\s*$")
                )
                visible_options = [
                    options.nth(option_index)
                    for option_index in range(options.count())
                    if options.nth(option_index).is_visible()
                ]
                if not visible_options:
                    options = menu.get_by_text(value, exact=True)
                    visible_options = [
                        options.nth(option_index)
                        for option_index in range(options.count())
                        if options.nth(option_index).is_visible()
                    ]
                if visible_options:
                    visible_options[0].click()
                    return
            raise RuntimeError(f"变量类型下拉菜单中未找到可见选项 {value!r}")
        raise RuntimeError(f"变量表单中无法唯一定位类型下拉框（选项 {value!r}）")

    labels = form.locator("label").filter(has_text=re.compile(rf"^\s*{re.escape(value)}\s*$"))
    visible_labels = [labels.nth(index) for index in range(labels.count()) if labels.nth(index).is_visible()]
    if len(visible_labels) == 1:
        visible_labels[0].click()
        return

    exact_text = form.get_by_text(value, exact=True)
    visible = [
        exact_text.nth(index)
        for index in range(exact_text.count())
        if exact_text.nth(index).is_visible()
    ]
    if len(visible) == 1:
        visible[0].click()
        return

    labeled = form.get_by_label(value, exact=True)
    if labeled.count() == 1 and labeled.is_visible():
        labeled.check()
        return
    raise RuntimeError(f"变量表单中无法唯一定位选项 {value!r}")


def _fill_variable_value(form: Any, data_type: str, assign_mode: str, value: str) -> None:
    if data_type == "数值" and assign_mode == "随机":
        field_names = ("randomMin", "randomMax")
    else:
        field_names = ("numValue",) if data_type == "数值" else ("stringValue",)
    for field_name in field_names:
        field = form.locator(f'input[name="{field_name}"]')
        if field.count() != 1 or not field.is_visible():
            raise RuntimeError(f"变量表单缺少唯一可见的 {field_name} 输入框")
        field.fill(value)


def _create_variables(
    page: Page,
    variables: list[dict[str, Any]],
    variable_names: set[str],
    manifest: dict[str, Any],
    string_assignments: set[str],
    fixture_values: dict[str, str],
    case_id: str,
    warnings: list[str],
) -> None:
    variables_by_name: dict[str, dict[str, Any]] = {}
    for variable in variables:
        name = variable.get("name")
        if isinstance(name, str) and name:
            variables_by_name.setdefault(name, variable)
    names_to_check = variable_names | set(variables_by_name)
    if not names_to_check:
        return
    _open_variable_manager(page)
    try:
        for name in sorted(names_to_check):
            variable = variables_by_name.get(name)
            type_corrected = (
                variable is not None
                and variable.get("data_type") == "数值"
                and (
                    name in string_assignments
                    or any(keyword.lower() in name.lower() for keyword in TEXT_VARIABLE_KEYWORDS)
                )
            )
            if type_corrected:
                reason = "代码写入字符串" if name in string_assignments else "变量名具有文本特征"
                warning = (
                    f"[类型修正] 用例 {case_id}：变量 {name} 在清单中为数值，"
                    f"{reason}，导入时按字符型处理（不影响原始 Excel 记录；请检查模型清单）"
                )
                warnings.append(warning)
                print(f"\033[33m{warning}\033[0m", flush=True)
            raw_value = variable.get("value") if variable is not None else None
            value = "" if raw_value is None else str(raw_value)
            fixture_adjusted = (
                variable is not None
                and not type_corrected
                and variable.get("data_type") == "数值"
                and not isinstance(raw_value, bool)
                and value.strip() == "0"
                and name in fixture_values
            )
            existing = page.get_by_text(name, exact=True)
            if any(
                existing.nth(index).is_visible()
                for index in range(existing.count())
            ):
                if type_corrected or fixture_adjusted:
                    raise RuntimeError(
                        f"用例 {case_id} 的变量 {name} 已存在，需同步"
                        f"{'字符类型及空初值' if type_corrected else '测试初值 ' + fixture_values[name]}；"
                        "尚未确认已有变量的编辑及保存方式，请先在测试工程中手动同步。"
                    )
                print(f"变量 {name} 已存在，跳过创建并复用。", flush=True)
                continue
            if variable is None:
                print(
                    f"警告：代码引用变量 {name!r}，但 parsed_config 未提供其创建信息；"
                    "无法安全推断变量类型或作用域。",
                    flush=True,
                )
                continue
            scope = variable.get("scope")
            data_type = "字符" if type_corrected else variable.get("data_type")
            resource = {"kind": "variable", "name": name}
            _track_resource(manifest, resource)
            create_button = page.get_by_role("button", name="新建变量")
            manager = create_button.locator(
                "xpath=ancestor::*[@role='dialog' or "
                "contains(concat(' ', normalize-space(@class), ' '), ' na-dialog-wrap ')][1]"
            )
            create_button.click()
            name_inputs = page.locator('input[name="valueName"]:visible')
            name_inputs.first.wait_for(state="visible", timeout=5000)
            if name_inputs.count() != 1:
                raise RuntimeError("新建变量表单中未找到唯一可见的 input[name='valueName']")
            name_input = name_inputs.first
            form = name_input.locator(
                "xpath=ancestor::*[self::form or @role='dialog' or "
                "contains(concat(' ', normalize-space(@class), ' '), ' na-dialog-wrap ')][1]"
            )
            if form.count() != 1:
                raise RuntimeError("无法定位新建变量表单所在的弹窗或表单")

            _choose_form_option(page, form, str(scope))
            _choose_form_option(page, form, str(data_type))
            assign_mode = str(variable.get("assign_mode") or "固定")
            if data_type == "数值":
                _choose_form_option(page, form, assign_mode)
            if type_corrected:
                value = ""
            elif fixture_adjusted:
                value = fixture_values[name]
                print(
                    f"[测试夹具] 变量 {name} 检测到门槛/扣减逻辑，临时初值从 0 调整为 {value}",
                    flush=True,
                )
            if data_type == "字符" and not value and not type_corrected:
                value = "测试文本"
            _fill_variable_value(
                form,
                str(data_type),
                assign_mode,
                value,
            )
            name_input = form.locator('input[name="valueName"]')
            if name_input.count() != 1 or not name_input.is_visible():
                raise RuntimeError("变量表单中未找到唯一可见的变量名输入框")
            name_input.fill(name)
            page.get_by_role("button", name="确定新建").click()
            if manager.count() == 1 and manager.is_visible():
                manager.evaluate(
                    """dialog => {
                      for (const element of dialog.querySelectorAll("*")) {
                        const style = getComputedStyle(element);
                        if (/(auto|scroll)/.test(style.overflowY) &&
                            element.scrollHeight > element.clientHeight &&
                            element.querySelector("table, [role='rowgroup'], [role='row']")) {
                          element.scrollTop = element.scrollHeight;
                        }
                      }
                    }"""
                )
            page.get_by_text(name, exact=True).last.wait_for(
                state="visible",
                timeout=15000,
            )
    finally:
        close_button = page.get_by_role("button", name="Close", exact=True)
        if close_button.count() and close_button.last.is_visible():
            close_button.last.click()


def _copy_ui_id(
    page: Page,
    context: BrowserContext,
    target_container_name: str | None = None,
    *,
    existing_ui_ids: set[str] | None = None,
    target_page: Any | None = None,
) -> str:
    items = page.locator(".cmd-ui-page-item")
    page.locator(".cmd-ui-page-item:visible").first.wait_for(
        state="visible", timeout=5000
    )
    try:
        context.grant_permissions(["clipboard-read", "clipboard-write"], origin=page.url)
    except PlaywrightError:
        pass
    for attempt in range(2):
        visible_items = [
            items.nth(index)
            for index in range(items.count())
            if items.nth(index).is_visible()
        ]
        if not visible_items:
            raise RuntimeError("当前高级 UI 容器没有可见分页，无法复制 ID")
        if target_page is not None:
            target_item = target_page
        else:
            active_items = [
                item
                for item in visible_items
                if item.evaluate(
                    """element => Array.from(element.classList).some(
                      name => /(^|[-_])(active|selected|current)($|[-_])/i.test(name)
                    ) || element.getAttribute("aria-selected") === "true"
                      || ["true", "page"].includes(element.getAttribute("aria-current"))"""
                )
            ]
            target_item = (
                active_items[-1]
                if attempt == 0 and active_items
                else visible_items[-1]
            )
        try:
            page.evaluate("() => navigator.clipboard.writeText('')")
        except PlaywrightError as exc:
            raise RuntimeError(f"清空高级 UI 剪贴板失败：{exc}") from exc
        target_item.click(button="right")
        menu_item = page.get_by_role("listitem").filter(has_text=re.compile(r"^复制ID$"))
        menu_item.wait_for(state="visible", timeout=5000)
        menu_item.last.click()
        try:
            ui_id = page.evaluate("() => navigator.clipboard.readText()").strip()
        except PlaywrightError as exc:
            raise RuntimeError(f"读取高级 UI 剪贴板 ID 失败：{exc}") from exc
        if not ui_id or "复制ID" in ui_id or "请替换" in ui_id:
            raise RuntimeError("当前高级 UI 分页未复制到有效 ID")
        if existing_ui_ids is None or ui_id not in existing_ui_ids:
            return ui_id
        if attempt == 0:
            page.wait_for_timeout(500)
    raise RuntimeError(
        f"高级 UI 容器 {target_container_name!r} 的 ID 与其他容器重复：{ui_id!r}"
    )


def _create_ui_container(
    page: Page,
    context: BrowserContext,
    manifest: dict[str, Any],
    existing_ui_ids: set[str],
) -> tuple[str, str]:
    while True:
        _wait_for_editor_idle(page)
        page.get_by_role("tab", name="UI界面").click()
        if not _wait_for_editor_idle(page):
            break
    _expand_advanced_ui_group(page)
    existing_page_ids = set(existing_ui_ids)
    page_items = page.locator(".cmd-ui-page-item")
    for index in range(page_items.count()):
        item = page_items.nth(index)
        if item.is_visible():
            existing_page_ids.add(
                _copy_ui_id(page, context, target_page=item)
            )
    generated = page.locator(".cmd-ui-tree__leaf-node .leaf-node__name")
    existing_names = {
        _tree_item_name(generated.nth(index))
        for index in range(generated.count())
    }
    add_button = _advanced_ui_group_row(page).get_by_title(
        "高级UI", exact=True
    )
    if add_button.count() != 1:
        raise RuntimeError("高级 UI 目录中未找到唯一的新建按钮")
    add_button.click()
    page.wait_for_timeout(300)
    _expand_advanced_ui_group(page)
    deadline = time.monotonic() + 10
    new_container = None
    while time.monotonic() < deadline:
        for index in range(generated.count()):
            candidate = generated.nth(index)
            name = _tree_item_name(candidate)
            if re.fullmatch(r"高级UI\d+", name) and name not in existing_names:
                if not candidate.is_visible():
                    _expand_advanced_ui_group(page)
                if candidate.is_visible():
                    new_container = candidate
                    break
        if new_container is not None:
            break
        page.wait_for_timeout(100)
    if new_container is None:
        raise RuntimeError("点击“高级UI”后未找到新建容器")
    container_name = _tree_item_name(new_container)
    if not container_name:
        raise RuntimeError("新建的高级 UI 容器没有可读取的名称")
    resource = {"kind": "ui", "name": container_name}
    _track_resource(manifest, resource)
    while True:
        _click_leaf_node(page, new_container)
        if not _wait_for_editor_idle(page):
            break
        page.get_by_role("tab", name="UI界面").click()
        _expand_advanced_ui_group(page)
        matches = _matching_ui_container_items(page, container_name)
        if len(matches) != 1:
            raise RuntimeError(f"刷新后无法唯一定位新建 UI 容器 {container_name!r}")
        new_container = matches[0]
    ui_id = _copy_ui_id(
        page,
        context,
        container_name,
        existing_ui_ids=existing_page_ids,
    )
    return container_name, ui_id


def _matching_logical_ui_ids(
    text: str,
    ui_ids: dict[str, str],
    self_ui_id: str | None,
) -> set[str]:
    def core_word(value: str) -> str:
        value = re.sub(
            r"请|替换为|替换成|实际|页面|界面|弹窗|面板|UI|ID|TODO",
            "",
            value,
            flags=re.IGNORECASE,
        )
        return "".join(re.findall(r"[\u4e00-\u9fff]+", value))

    def normalized(value: str) -> str:
        value = re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", value.lower())
        value = re.sub(r"^ui", "", value)
        return re.sub(r"(?:ui)?id$|ui$", "", value)

    logical_ids = [
        (name, ui_id)
        for name, ui_id in ui_ids.items()
        if not re.fullmatch(r"高级UI\d+", name)
    ]
    text_normalized = normalized(text)
    equal = {
        ui_id
        for name, ui_id in logical_ids
        if len(normalized(name)) >= 2 and normalized(name) == text_normalized
    }
    if equal:
        return equal
    def without_noise(value: str) -> str:
        return re.sub(
            r"请替换成|请替换为|替换成|替换为|聊天\s*UI(?:的)?\s*UIID|"
            r"实际|真实|占位|页面|界面|弹窗|面板|UIID|UI|ID|TODO|的",
            "",
            value,
            flags=re.IGNORECASE,
        )

    text_without_noise = without_noise(text)
    numbered_keywords = re.findall(r"([\u4e00-\u9fff]{2,})(\d+)", text_without_noise)
    if numbered_keywords:
        numbered = set()
        for name, ui_id in logical_ids:
            candidate = without_noise(name)
            numbers = set(re.findall(r"\d+", candidate))
            if any(keyword in candidate and number in numbers for keyword, number in numbered_keywords):
                numbered.add(ui_id)
        if numbered:
            return numbered
    exact = {
        ui_id
        for name, ui_id in logical_ids
        if len(normalized(name)) >= 2 and normalized(name) in text_normalized
    }
    if exact:
        return exact
    text_core = core_word(text)
    return {
        ui_id
        for name, ui_id in logical_ids
        if text_core and core_word(name) and (
            text_core in core_word(name) or core_word(name) in text_core
        )
    }


def _replace_ui_id_placeholders(
    code: str,
    ui_ids: dict[str, str],
    self_ui_id: str | None = None,
    applied_warnings: list[str] | None = None,
) -> tuple[str, list[str]]:
    warnings = []

    def replace(match: re.Match[str]) -> str:
        line_start = code.rfind("\n", 0, match.start()) + 1
        line_prefix = code[line_start : match.start()]
        block_start = code.rfind("/*", 0, match.start())
        block_end = code.rfind("*/", 0, match.start())
        if line_prefix.lstrip().startswith("//") or block_start > block_end:
            return match.group(0)
        value = match.group("value")
        if not PLACEHOLDER_MARKER.search(value):
            return match.group(0)
        unique_ids = list(_matching_logical_ui_ids(value, ui_ids, self_ui_id))
        if not unique_ids and len(set(ui_ids.values())) == 1:
            unique_ids = list(set(ui_ids.values()))
            if applied_warnings is not None:
                applied_warnings.append(
                    f"UI 占位符 {value!r} 未能按名称匹配，已使用当前 Case 唯一的 UI ID {unique_ids[0]!r}"
                )
        if len(unique_ids) == 1:
            return f"{match.group('prefix')}{match.group('quote')}{unique_ids[0]}{match.group('quote')}{match.group('suffix')}"
        warnings.append(f"无法唯一匹配 UI 占位符：{value}")
        return match.group(0)

    return UI_ID_FIELD.sub(replace, code), warnings


def _replace_unmapped_ui_ids(
    code: str,
    known_ui_ids: set[str],
    ui_ids: dict[str, str],
    self_ui_id: str | None = None,
) -> tuple[str, list[str]]:
    warnings: list[str] = []
    seen_values: set[str] = set()
    call_ui_id_field = re.compile(
        r"(?P<prefix>\bac\.callUI\s*\(\s*\{[^}]*?\buiId\s*:\s*)"
        r"(?P<quote>['\"])(?P<value>[^'\"\r\n]*)(?P=quote)"
        r"(?P<suffix>[ \t]*,?)",
        re.DOTALL,
    )

    matches = list(call_ui_id_field.finditer(code))

    def is_commented(match: re.Match[str]) -> bool:
        line_start = code.rfind("\n", 0, match.start()) + 1
        line_prefix = code[line_start:match.start()]
        block_start = code.rfind("/*", 0, match.start())
        block_end = code.rfind("*/", 0, match.start())
        return line_prefix.lstrip().startswith("//") or block_start > block_end

    referenced_ids = {
        match.group("value")
        for match in matches
        if match.group("value") in known_ui_ids and not is_commented(match)
    }
    resolved_values: dict[str, str] = {}

    def replace(match: re.Match[str]) -> str:
        if is_commented(match):
            return match.group(0)
        value = match.group("value")
        if value in known_ui_ids:
            return match.group(0)
        if value in resolved_values:
            target = resolved_values[value]
        else:
            candidates = _matching_logical_ui_ids(value, ui_ids, self_ui_id)
            if not candidates:
                object_end = code.find("}", match.end())
                object_tail = code[match.end():object_end] if object_end != -1 else ""
                name_match = re.search(
                    r"\bname\s*:\s*(['\"])([^'\"\r\n]*)\1",
                    match.group("prefix") + object_tail,
                )
                if name_match:
                    candidates = _matching_logical_ui_ids(
                        name_match.group(2), ui_ids, self_ui_id
                    )
            if not candidates:
                line_end = code.find("\n", match.end())
                line_tail = code[match.end():line_end if line_end != -1 else len(code)]
                if "//" in line_tail:
                    candidates = _matching_logical_ui_ids(
                        line_tail.split("//", 1)[1], ui_ids, self_ui_id
                    )
            available_ids = known_ui_ids - {self_ui_id}
            if not candidates:
                if len(known_ui_ids) == 1:
                    candidates = known_ui_ids
                else:
                    candidates = available_ids - referenced_ids
                    if not candidates and len(available_ids) == 1:
                        candidates = available_ids
                        warnings.append(
                            f"uiId {value!r} 未能按名称匹配，复用唯一候选 UI；"
                            "该兜底可能不是代码所需界面"
                        )
            if len(candidates) == 1:
                target = next(iter(candidates))
                referenced_ids.add(target)
            elif not available_ids:
                target = FALLBACK_UI_ID
            else:
                raise RuntimeError(
                    f"uiId {value!r} 无法唯一匹配当前 Case 的 UI；"
                    f"候选 ID：{sorted(candidates or available_ids)}"
                )
            resolved_values[value] = target
        if value not in seen_values:
            warnings.append(
                f"uiId {value!r} 不属于当前 Case 创建的 UI，已替换为 {target!r}"
            )
            seen_values.add(value)
        return f"{match.group('prefix')}{match.group('quote')}{target}{match.group('quote')}{match.group('suffix')}"

    return call_ui_id_field.sub(replace, code), warnings


def _normalize_plot_path(value: str) -> str:
    segments = [
        segment
        for segment in value.strip().replace("\\", "/").split("/")
        if segment and segment != "."
    ]
    if segments and segments[-1].lower().endswith(".js"):
        segments[-1] = segments[-1][:-3]
    return "/".join(segments)


def _replace_unmapped_jump_targets(
    code: str,
    case_plot_paths: dict[str, str],
) -> tuple[str, list[str]]:
    warnings: list[str] = []
    seen_targets: set[str] = set()

    def replace(match: re.Match[str]) -> str:
        line_start = code.rfind("\n", 0, match.start()) + 1
        line_prefix = code[line_start : match.start()]
        block_start = code.rfind("/*", 0, match.start())
        block_end = code.rfind("*/", 0, match.start())
        if line_prefix.lstrip().startswith("//") or block_start > block_end:
            return match.group(0)
        literal = match.group("literal")
        target = literal[1:-1]
        normalized_target = _normalize_plot_path(target)
        mapped_target = case_plot_paths.get(normalized_target)
        if mapped_target is not None:
            if mapped_target == target:
                return match.group(0)
            return f"{match.group('prefix')}{json.dumps(mapped_target, ensure_ascii=False)}"
        if normalized_target not in seen_targets:
            warnings.append(
                f"ac.jump 目标 {target!r} 不在当前 Case 创建的剧情脚本中，"
                f"已固定替换为 {FALLBACK_PLOT_ID!r}"
            )
            seen_targets.add(normalized_target)
        return f"{match.group('prefix')}'{FALLBACK_PLOT_ID}'"

    return JUMP_PLOT_PROPERTY.sub(replace, code), warnings


def _prepare_case_code(
    code: str,
    ui_ids: dict[str, str],
    case_ui_ids: set[str],
    case_plot_paths: dict[str, str],
    warnings: list[str],
    self_ui_id: str | None = None,
) -> str:
    code, _ = _replace_ui_id_placeholders(code, ui_ids, self_ui_id, warnings)
    code, unmapped_ui_warnings = _replace_unmapped_ui_ids(
        code, case_ui_ids, ui_ids, self_ui_id
    )
    warnings.extend(unmapped_ui_warnings)
    code, unresolved = _replace_ui_id_placeholders(code, ui_ids, self_ui_id, warnings)
    if unresolved:
        raise RuntimeError("；".join(unresolved))
    code, jump_warnings = _replace_unmapped_jump_targets(
        code,
        case_plot_paths,
    )
    warnings.extend(jump_warnings)
    return _replace_test_res_ids(code)


def _wait_for_editor_idle(page: Page, timeout_seconds: float = 8) -> bool:
    deadline = time.monotonic() + timeout_seconds
    reloaded = False
    while page.locator(".spin-show-back:visible").count():
        if time.monotonic() >= deadline:
            print(
                f"编辑器加载遮罩等待超过 {timeout_seconds:g} 秒，正在刷新页面。",
                flush=True,
            )
            page.reload(wait_until="domcontentloaded")
            page.wait_for_timeout(2000)
            reloaded = True
            deadline = time.monotonic() + timeout_seconds
        page.wait_for_timeout(100)
    return reloaded


def _current_editor_state(
    page: Page,
    expected_code: str | None = None,
) -> dict[str, Any]:
    state = page.evaluate(
        """expected => {
          const visible = element => {
            const rect = element.getBoundingClientRect();
            const style = window.getComputedStyle(element);
            return rect.width > 0
              && rect.height > 0
              && style.display !== "none"
              && style.visibility !== "hidden"
              && style.opacity !== "0";
          };
          const activeCodeMode = Array.from(document.querySelectorAll(
            "div.na-ide-editor__head_code"
          )).some(element => {
            const rect = element.getBoundingClientRect();
            return visible(element)
              && rect.top > 110
              && element.classList.contains("na-ide-editor__head_active");
          });
          const editors = Array.from(
            document.querySelectorAll(".CodeMirror")
          ).filter(visible);
          const wrapper = editors[editors.length - 1];
          const cm = wrapper && wrapper.CodeMirror;
          if (!cm || typeof cm.getValue !== "function") {
            return {
              available: false,
              code_mode_active: activeCodeMode,
              length: 0,
              matches_expected: false
            };
          }
          const value = cm.getValue();
          const normalize = text => text.replace(/\\r\\n?/g, "\\n").trim();
          return {
            available: true,
            code_mode_active: activeCodeMode || Boolean(cm),
            length: value.trim().length,
            matches_expected: typeof expected === "string"
              ? normalize(value) === normalize(expected)
              : null
          };
        }""",
        expected_code,
    )
    if not isinstance(state, dict):
        raise RuntimeError("无法读取当前代码编辑器状态")
    return state


def _log_editor_state(
    page: Page,
    file_name: str,
    stage: str,
    expected_code: str | None = None,
) -> dict[str, Any]:
    state = _current_editor_state(page, expected_code)
    length = state.get("length", 0) if state.get("available") else 0
    print(
        f"[auto_verify] {stage}: 文件={file_name}, "
        f"代码模式={'已激活' if state.get('code_mode_active') else '未激活'}, "
        f"CodeMirror字符数={length}, "
        f"目标代码匹配={state.get('matches_expected')}",
        flush=True,
    )
    return state


def _wait_for_editor_code(
    page: Page,
    file_name: str,
    expected_code: str,
    timeout_seconds: float = 10,
) -> dict[str, Any]:
    deadline = time.monotonic() + timeout_seconds
    state: dict[str, Any] = {}
    while time.monotonic() < deadline:
        state = _current_editor_state(page, expected_code)
        if (
            state.get("available")
            and state.get("code_mode_active")
            and state.get("length", 0) > 0
            and state.get("matches_expected")
        ):
            return _log_editor_state(
                page,
                file_name,
                "开始测试前校验",
                expected_code,
            )
        page.wait_for_timeout(100)
    _log_editor_state(
        page,
        file_name,
        "开始测试前校验失败",
        expected_code,
    )
    raise RuntimeError(
        f"目标剧情文件 {file_name!r} 的 CodeMirror 内容为空或与写入代码不一致，"
        "已阻止开始测试；"
        f"实际字符数={state.get('length', 0)}，"
        f"目标代码匹配={state.get('matches_expected')}"
    )


def _switch_to_code_mode(page: Page, file_name: str) -> bool:
    if page.locator(".CodeMirror:visible").count() > 0 or page.locator(
        ".CodeMirror textarea:visible"
    ).count() > 0:
        return True

    code_editors = page.locator(".CodeMirror:visible")
    overlay_candidates = page.locator(
        '[role="dialog"]:visible, [role="tabpanel"]:visible, [role="menu"]:visible, '
        '[class*="modal"]:visible, [class*="Modal"]:visible, '
        '[class*="panel"]:visible, [class*="Panel"]:visible, '
        '[class*="popover"]:visible'
    )

    for _ in range(3):
        try:
            page.locator(".spin-show-back:visible").first.wait_for(
                state="hidden",
                timeout=2000,
            )
        except PlaywrightTimeoutError:
            pass

        if code_editors.count() > 0:
            _log_editor_state(page, file_name, "切换代码模式后")
            return True

        data_overlays = []
        for index in range(overlay_candidates.count()):
            overlay = overlay_candidates.nth(index)
            overlay_text = overlay.evaluate(
                """element => [
                  element.innerText || element.textContent || "",
                  element.getAttribute("title") || "",
                  element.getAttribute("aria-label") || ""
                ].join(" ")"""
            )
            if "数据" in overlay_text:
                data_overlays.append(overlay)

        if data_overlays:
            for overlay in data_overlays:
                close_buttons = overlay.get_by_role(
                    "button",
                    name=re.compile(r"^(?:Close|关闭|取消|返回)$", re.IGNORECASE),
                )
                visible_close_buttons = [
                    close_buttons.nth(index)
                    for index in range(close_buttons.count())
                    if close_buttons.nth(index).is_visible()
                ]
                if len(visible_close_buttons) == 1:
                    visible_close_buttons[0].click(force=True)
                else:
                    page.keyboard.press("Escape")
            page.wait_for_timeout(100)
            if code_editors.count() > 0 or page.locator(
                ".CodeMirror textarea:visible"
            ).count() > 0:
                return True

        toggles = page.locator(':text("代码模式")')
        for index in range(toggles.count()):
            toggle = toggles.nth(index)
            if not toggle.is_visible():
                continue
            allowed = toggle.evaluate(
                """element => {
                  const ownText = [
                    element.innerText || element.textContent || "",
                    element.getAttribute("title") || "",
                    element.getAttribute("aria-label") || ""
                  ].join(" ");
                  if (/数据/.test(ownText)) return false;
                  if (element.closest(
                    'header, nav, [role="banner"], [role="navigation"]'
                  )) return false;
                  let ancestor = element.parentElement;
                  while (ancestor && ancestor !== document.body) {
                    const className = String(ancestor.className || "");
                    const id = ancestor.id || "";
                    const isGlobalNavigation =
                      /(nav|header|topbar|toolbar)/i.test(className + " " + id);
                    if (isGlobalNavigation) {
                      const text = ancestor.innerText || ancestor.textContent || "";
                      if (["剧情", "UI", "函数", "数据"].every(label =>
                        text.includes(label)
                      )) return false;
                    }
                    ancestor = ancestor.parentElement;
                  }
                  return true;
                }"""
            )
            box = toggle.bounding_box() if allowed else None
            if box:
                page.mouse.click(
                    box["x"] + box["width"] / 2,
                    box["y"] + box["height"] / 2,
                )
                break
        page.wait_for_timeout(800)

    try:
        page.locator(".spin-show-back:visible").first.wait_for(
            state="hidden",
            timeout=2000,
        )
    except PlaywrightTimeoutError:
        pass
    if code_editors.count() > 0 or page.locator(
        ".CodeMirror textarea:visible"
    ).count() > 0:
        _log_editor_state(page, file_name, "切换代码模式后")
        return True
    _log_editor_state(page, file_name, "切换代码模式后未出现 CodeMirror")
    raise RuntimeError(
        f"文件 {file_name!r} 切换代码模式后未出现激活的 CodeMirror"
    )


def _save_editor_code(page: Page, code: str, file_name: str) -> None:
    page.locator(".CodeMirror:visible").last.evaluate(
        """editor => {
          const input = editor && editor.CodeMirror &&
            editor.CodeMirror.getInputField
            ? editor.CodeMirror.getInputField()
            : document.activeElement;
          if (input && typeof input.blur === "function") input.blur();
        }"""
    )
    page.wait_for_timeout(1000)


def _paste_code(
    page: Page,
    code: str,
    file_name: str,
    reopen: Callable[[], None],
) -> None:
    if not code.strip():
        raise RuntimeError(f"拒绝向文件 {file_name!r} 写入空代码")
    while True:
        if _wait_for_editor_idle(page):
            reopen()
        _switch_to_code_mode(page, file_name)
        if not _wait_for_editor_idle(page):
            break
        reopen()
    last_state: dict[str, Any] = {}
    for attempt in range(1, 5):
        code_mirror = page.locator(".CodeMirror:visible").last
        try:
            code_mirror.wait_for(state="visible", timeout=5000)
        except PlaywrightError as exc:
            raise RuntimeError(
                f"文件 {file_name!r} 的 CodeMirror 在粘贴前消失"
            ) from exc
        code_mirror.click(force=True)
        page.keyboard.press("Control+A")
        page.keyboard.press("Backspace")
        page.keyboard.insert_text(code)
        last_state = _log_editor_state(
            page,
            file_name,
            f"粘贴代码后（第 {attempt}/4 次）",
            code,
        )
        if (
            last_state.get("available")
            and last_state.get("code_mode_active")
            and last_state.get("length", 0) > 0
            and last_state.get("matches_expected")
        ):
            _save_editor_code(page, code, file_name)
            return
        if attempt < 4:
            page.wait_for_timeout(800)

    raise RuntimeError(
        f"文件 {file_name!r} 写入后 CodeMirror 校验失败；"
        f"实际字符数={last_state.get('length', 0)}，"
        f"目标代码匹配={last_state.get('matches_expected')}；已重试 3 次"
    )


def _create_ui_file(
    page: Page,
    context: BrowserContext,
    file_entry: dict[str, Any],
    code: str,
    expected_ui_id: str,
) -> None:
    container_name = file_entry["container_name"]
    file_name = str(file_entry.get("file_name") or "分页1")

    def reopen() -> None:
        while True:
            _wait_for_editor_idle(page)
            page.get_by_role("tab", name="UI界面").click()
            if _wait_for_editor_idle(page):
                continue
            containers = _matching_ui_container_items(page, container_name)
            if not containers:
                _expand_advanced_ui_group(page)
                containers = _matching_ui_container_items(page, container_name)
            if len(containers) != 1:
                raise RuntimeError(
                    f"无法唯一定位高级 UI 容器 {container_name!r}（找到 {len(containers)} 项）"
                )
            _click_leaf_node(page, containers[0])
            if _wait_for_editor_idle(page):
                continue
            page.locator(".cmd-ui-page-item:visible").first.wait_for(
                state="visible", timeout=5000
            )
            items = page.locator(".cmd-ui-page-item")
            target_entry = None
            deadline = time.monotonic() + 10
            reloaded = False
            while time.monotonic() < deadline:
                for index in range(items.count()):
                    item = items.nth(index)
                    if not item.is_visible():
                        continue
                    ui_id = _copy_ui_id(
                        page,
                        context,
                        container_name,
                        target_page=item,
                    )
                    if ui_id == expected_ui_id:
                        target_entry = item
                        break
                if target_entry is not None:
                    break
                if _wait_for_editor_idle(page):
                    reloaded = True
                    break
                page.wait_for_timeout(100)
            if reloaded:
                continue
            if target_entry is None:
                raise RuntimeError(
                    f"容器 {container_name!r} 找不到 ID 为 {expected_ui_id!r} 的可见分页"
                )
            if _wait_for_editor_idle(page):
                continue
            target_entry.dblclick()
            if not _wait_for_editor_idle(page):
                return

    reopen()
    _paste_code(page, code, f"{container_name}/{file_name}", reopen)


def _create_script_file(
    page: Page,
    file_entry: dict[str, Any],
    code: str | None,
    manifest: dict[str, Any],
) -> str:
    root_type = str(file_entry["root_type"])
    if root_type != "剧情":
        raise ValueError(f"仅支持创建剧情脚本，不支持 {root_type!r}")
    file_entry["sub_folder"] = ""
    file_name = str(file_entry.get("file_name") or "")
    if not file_name:
        raise ValueError(f"{root_type} 文件缺少 file_name")
    display_name = Path(file_name).stem
    resource = {
        "kind": "script",
        "root_type": root_type,
        "sub_folder": "",
        "name": display_name,
    }
    page.get_by_role("tab", name="剧情").click()
    root_node = _script_root_node(page, root_type)
    existing_root_items = _matching_script_items(
        page,
        root_type,
        display_name,
        visible_only=False,
    )
    if existing_root_items:
        raise RuntimeError(
            f"拒绝复用或覆盖已存在的 {root_type} 脚本 {display_name!r}"
        )

    _track_resource(manifest, resource)
    root_node = _select_script_root(page, root_type)
    add_button = root_node.get_by_role("button", name=root_type, exact=True)
    if add_button.count() != 1:
        raise RuntimeError(f"无法唯一定位“{root_type}”根目录的新建按钮")
    add_button.click()
    textbox = page.locator(".leaf-node input:visible").last
    textbox.wait_for(state="visible", timeout=10000)
    textbox.fill(display_name)
    textbox.press("Enter")
    deadline = time.monotonic() + 10
    root_items = []
    while time.monotonic() < deadline:
        root_items = _matching_script_items(page, root_type, display_name)
        if root_items:
            break
        page.wait_for_timeout(100)
    if not root_items:
        raise RuntimeError(
            f"新建脚本 {display_name!r} 后未找到根目录文件"
        )
    if len(root_items) > 1:
        raise RuntimeError(
            f"新建剧情文件 {display_name!r} 后找到多个同名节点，拒绝继续"
        )
    folder_path = _script_folder_path_for_item(root_items[0], root_type)
    file_entry["sub_folder"] = folder_path
    if folder_path:
        print(
            f"编辑器将“{root_type}”脚本置于章节/文件夹 {folder_path!r}；"
            "复用该位置以避免重复新建。",
            flush=True,
        )
    _click_leaf_node(page, root_items[0])
    file_label = f"{folder_path}/{display_name}" if folder_path else display_name
    _log_editor_state(page, file_label, "新建剧情文件并选中")
    _save_json(MANIFEST_FILE, manifest)
    if code is not None:
        _edit_script_file(page, file_entry, code)
    return _normalize_plot_path(
        file_label
    )


def _edit_script_file(page: Page, file_entry: dict[str, Any], code: str) -> None:
    root_type = str(file_entry["root_type"])
    if root_type != "剧情":
        raise ValueError(f"仅支持编辑剧情脚本，不支持 {root_type!r}")
    display_name = Path(str(file_entry["file_name"])).stem
    folder_path = str(file_entry.get("sub_folder") or "")

    def reopen() -> None:
        while True:
            _wait_for_editor_idle(page)
            page.get_by_role("tab", name="剧情").click()
            if _wait_for_editor_idle(page):
                continue
            matches = _matching_script_items(
                page,
                root_type,
                display_name,
                folder_path=folder_path,
            )
            if len(matches) != 1:
                raise RuntimeError(
                    f"无法按路径 {folder_path!r} 唯一定位待写入的 "
                    f"{root_type} 脚本 {display_name!r}（匹配 {len(matches)} 项）"
                )
            _click_leaf_node(page, matches[0])
            if not _wait_for_editor_idle(page):
                return

    file_label = f"{folder_path}/{display_name}" if folder_path else display_name
    reopen()
    _log_editor_state(page, file_label, "打开剧情文件")
    _paste_code(page, code, file_label, reopen)
    file_entry["_written_code"] = code


def _script_root_node(page: Page, root_type: str) -> Any:
    root_names = page.locator(".parent-node__name").filter(
        has_text=re.compile(rf"^{re.escape(root_type)}$")
    )
    if root_names.count() != 1:
        raise RuntimeError(f"无法唯一定位“{root_type}”根目录")
    return root_names.locator(
        "xpath=ancestor::li[contains(@class, 'parent-node')]"
    ).first


def _select_script_root(page: Page, root_type: str) -> Any:
    root_node = _script_root_node(page, root_type)
    root_name = root_node.locator(".parent-node__name").filter(
        has_text=re.compile(rf"^{re.escape(root_type)}$")
    )
    if root_name.count() != 1:
        raise RuntimeError(f"无法唯一定位“{root_type}”根目录名称")
    children = root_node.locator(":scope > ul.parent-node__overlay")
    if not children.is_visible():
        expand_buttons = root_name.locator("xpath=..").locator(
            "button.parent-node__bt-expand"
        )
        visible_buttons = [
            expand_buttons.nth(index)
            for index in range(expand_buttons.count())
            if expand_buttons.nth(index).is_visible()
        ]
        if visible_buttons:
            visible_buttons[0].click()
        else:
            root_name.click()
        try:
            children.wait_for(state="visible", timeout=5000)
        except PlaywrightError as exc:
            raise RuntimeError(f"无法展开“{root_type}”根目录") from exc
    return root_node


def _matching_script_items(
    page: Page,
    root_type: str,
    display_name: str,
    *,
    visible_only: bool = True,
    folder_path: str | None = None,
) -> list[Any]:
    items = page.locator(".leaf-node__name")
    matching_items = [
        items.nth(index)
        for index in range(items.count())
        if (not visible_only or items.nth(index).is_visible())
        and _tree_item_name(items.nth(index)) == display_name
    ]
    if folder_path is not None:
        normalized_folder_path = _normalize_plot_path(folder_path)
        return [
            item
            for item in matching_items
            if _normalize_plot_path(
                _script_folder_path_for_item(item, root_type)
            )
            == normalized_folder_path
        ]
    root_items = [
        item
        for item in matching_items
        if not _script_folder_path_for_item(item, root_type)
    ]
    return root_items or matching_items


def _script_folder_path_for_item(item: Any, root_type: str) -> str:
    folders = item.evaluate(
        """element => {
          const names = [];
          let node = element.closest("li.leaf-node");
          while (node) {
            const overlay = node.parentElement.closest("ul.parent-node__overlay");
            const parent = overlay && overlay.closest("li.parent-node");
            const name = parent && parent.querySelector(".parent-node__name");
            if (!parent || !name) break;
            names.unshift(name.getAttribute("title") || name.innerText.trim());
            node = parent;
          }
          return names;
        }"""
    )
    return "/".join(
        str(name)
        for name in folders
        if name and str(name) != root_type
    )


def _collect_red_overlays(context: BrowserContext) -> list[str]:
    messages = []
    for page in context.pages:
        try:
            values = page.evaluate(
                "() => window.__autoVerifyRedErrors || []"
            )
        except PlaywrightError:
            continue
        if isinstance(values, list):
            messages.extend(str(value) for value in values if value)
    return list(dict.fromkeys(messages))


def _perform_test_action(page: Page, action: dict[str, Any]) -> None:
    if action.get("action") != "click":
        raise ValueError(f"不支持的测试动作：{action.get('action')!r}")

    target = str(action.get("target") or "").strip()
    x = action.get("x")
    y = action.get("y")
    if x is not None or y is not None:
        if (
            isinstance(x, bool)
            or isinstance(y, bool)
            or not isinstance(x, (int, float))
            or not isinstance(y, (int, float))
            or not 0 <= x <= 1280
            or not 0 <= y <= 720
        ):
            raise ValueError("测试动作坐标必须在 x=0..1280、y=0..720 范围内")
        visible_canvases = []
        for frame in page.frames:
            canvases = frame.locator("canvas")
            for index in range(canvases.count()):
                canvas = canvases.nth(index)
                box = canvas.bounding_box() if canvas.is_visible() else None
                if box is not None and box["width"] and box["height"]:
                    visible_canvases.append((canvas, box))
        if visible_canvases:
            canvas, box = max(
                visible_canvases,
                key=lambda item: item[1]["width"] * item[1]["height"],
            )
            canvas.click(
                position={
                    "x": x / 1280 * box["width"],
                    "y": y / 720 * box["height"],
                }
            )
            return

    if target:
        visible = []
        for frame in page.frames:
            matches = frame.get_by_text(target, exact=True)
            visible.extend(
                matches.nth(index)
                for index in range(matches.count())
                if matches.nth(index).is_visible()
            )
        if len(visible) == 1:
            visible[0].click()
            return
        if len(visible) > 1:
            raise RuntimeError(f"测试动作目标 {target!r} 匹配到多个可见元素")
    raise RuntimeError(
        f"无法执行测试点击：目标 {target!r} 不可见，且没有可用画布坐标"
    )


def _run_preview(
    page: Page,
    story_file: dict[str, Any],
) -> Page:
    story_name = Path(str(story_file.get("file_name") or "")).stem
    folder_path = str(story_file.get("sub_folder") or "")
    story_items = _matching_script_items(
        page,
        "剧情",
        story_name,
        folder_path=folder_path,
    )
    if not story_items:
        raise RuntimeError(f"找不到目标剧情文件 {story_name!r}")
    if len(story_items) != 1:
        raise RuntimeError(
            f"目标剧情文件 {folder_path!r}/{story_name!r} "
            f"匹配到 {len(story_items)} 个节点，拒绝启动"
        )
    expected_code = story_file.get("_written_code")
    if not isinstance(expected_code, str) or not expected_code.strip():
        raise RuntimeError(
            f"目标剧情文件 {folder_path!r}/{story_name!r} 没有已校验的写入代码，"
            "拒绝启动"
        )

    file_label = f"{folder_path}/{story_name}" if folder_path else story_name
    _wait_for_editor_code(page, file_label, expected_code)
    _click_leaf_node(page, story_items[0], button="right")
    start_menu = page.get_by_text("从此剧情开始测试", exact=True)
    menu_deadline = time.monotonic() + 5
    visible_start_menu = []
    while time.monotonic() < menu_deadline:
        visible_start_menu = [
            start_menu.nth(index)
            for index in range(start_menu.count())
            if start_menu.nth(index).is_visible()
        ]
        if visible_start_menu:
            break
        page.wait_for_timeout(100)
    if len(visible_start_menu) != 1:
        raise RuntimeError(
            "目标剧情右键菜单中可见的“从此剧情开始测试”数量不是 1："
            f"{len(visible_start_menu)}"
        )
    _wait_for_editor_code(page, file_label, expected_code)
    with page.expect_popup(timeout=15000) as popup_info:
        visible_start_menu[0].evaluate("element => element.click()")
    preview_page = popup_info.value
    preview_page.wait_for_load_state("networkidle", timeout=60000)
    preview_page.get_by_role("button", name="开始测试").click()
    preview_page.wait_for_timeout(3000)
    return preview_page


def _capture_final_vars_snapshot(page: Page) -> str:
    engine_frames = [
        frame for frame in page.frames if "enginejs/index.html" in frame.url
    ]
    if not engine_frames:
        result = {
            "status": "unavailable",
            "reason": "未找到游戏运行时 iframe",
        }
    else:
        try:
            result = engine_frames[-1].evaluate(
                """() => {
                  if (typeof ac === "undefined") {
                    return {
                      status: "unavailable",
                      reason: "游戏运行时未向 evaluate 暴露 ac",
                    };
                  }
                  if (!ac.var || typeof ac.var !== "object") {
                    return {
                      status: "unavailable",
                      reason: "ac.var 不是可读取的对象",
                    };
                  }
                  try {
                    const serialized = JSON.stringify(ac.var);
                    if (typeof serialized !== "string") {
                      return {
                        status: "error",
                        reason: "ac.var 无法序列化为 JSON",
                      };
                    }
                    return {
                      status: "captured",
                      variables: JSON.parse(serialized),
                    };
                  } catch (error) {
                    return { status: "error", reason: String(error) };
                  }
                }"""
            )
        except PlaywrightError as exc:
            result = {
                "status": "error",
                "reason": f"读取游戏变量失败：{exc}",
            }
    return json.dumps(result, ensure_ascii=False, default=str)


def _save_verification_screenshot(page: Page, case_id: str) -> str:
    directory = Path(__file__).with_name("verify_screenshots")
    directory.mkdir(parents=True, exist_ok=True)
    safe_id = re.sub(r"[^A-Za-z0-9._-]+", "_", case_id)
    output = directory / f"{safe_id}.png"
    page.screenshot(path=str(output), full_page=True)
    return str(output)


def _screenshot(page: Page, case_id: str) -> str:
    directory = Path(__file__).with_name("error_screenshots")
    directory.mkdir(parents=True, exist_ok=True)
    safe_id = re.sub(r"[^A-Za-z0-9._-]+", "_", case_id)
    output = directory / f"{safe_id}.png"
    page.screenshot(path=str(output), full_page=True)
    return str(output)


def _story_path_aliases(
    story_files: list[dict[str, Any]],
    actual_paths: dict[int, str] | None = None,
) -> set[str]:
    aliases: set[str] = set()
    actual_paths = actual_paths or {}
    for entry in story_files:
        file_names = {
            str(entry.get("_source_file_name") or ""),
            str(entry.get("file_name") or ""),
        }
        source_folder = str(entry.get("_source_sub_folder") or "")
        for file_name in file_names:
            stem = Path(file_name).stem
            if not stem:
                continue
            aliases.add(_normalize_plot_path(stem))
            if source_folder:
                aliases.add(_normalize_plot_path(f"{source_folder}/{stem}"))
            aliases.add(_normalize_plot_path(f"剧情/{stem}"))
            if source_folder:
                aliases.add(
                    _normalize_plot_path(f"剧情/{source_folder}/{stem}")
                )
        actual_path = actual_paths.get(id(entry))
        if actual_path:
            aliases.add(_normalize_plot_path(actual_path))
    return {alias for alias in aliases if alias}


def _story_path_map(
    story_files: list[dict[str, Any]],
    actual_paths: dict[int, str],
) -> dict[str, str]:
    path_map: dict[str, str] = {}
    for entry in story_files:
        actual_path = actual_paths.get(id(entry))
        if not actual_path:
            continue
        for alias in _story_path_aliases([entry], actual_paths):
            path_map[alias] = actual_path
    return path_map


def _select_entry_story_file(
    story_files: list[dict[str, Any]],
    ui_files: list[dict[str, Any]],
) -> dict[str, Any] | None:
    if not story_files:
        return None
    for entry in story_files:
        entry.setdefault("_source_file_name", str(entry.get("file_name") or ""))
        entry.setdefault("_source_sub_folder", str(entry.get("sub_folder") or ""))
    if len(story_files) == 1:
        return story_files[0]

    all_aliases = {
        id(entry): _story_path_aliases([entry])
        for entry in story_files
    }
    scores: dict[int, int] = {}
    for entry in story_files:
        code = str(entry.get("code") or "")
        score = len(AC_CALL_UI.findall(code)) if ui_files else 0
        for match in JUMP_PLOT_PROPERTY.finditer(code):
            target = _normalize_plot_path(match.group("literal")[1:-1])
            if any(
                target in aliases
                for other in story_files
                if other is not entry
                for aliases in (all_aliases[id(other)],)
            ):
                score += 1
        scores[id(entry)] = score

    best_score = max(scores.values(), default=0)
    best_entries = [
        entry for entry in story_files if scores[id(entry)] == best_score
    ]
    return best_entries[0] if best_score > 0 and len(best_entries) == 1 else None


def _return_to_story_tab(page: Page) -> None:
    while True:
        _wait_for_editor_idle(page)
        page.get_by_role("tab", name="剧情").click()
        if not _wait_for_editor_idle(page):
            return


def _append_missing_entry_dispatch(
    code: str,
    ui_files: list[dict[str, Any]],
    ui_ids: dict[str, str],
    secondary_story_files: list[dict[str, Any]],
    story_paths: dict[int, str],
) -> str:
    existing_ui_ids = {
        match.group("value")
        for match in UI_ID_FIELD.finditer(code)
    }
    dispatch: list[str] = []
    candidates: list[tuple[int, str]] = []
    for entry in ui_files:
        ui_id = ui_ids.get(str(entry.get("container_name") or ""))
        if not ui_id:
            continue
        name = str(
            entry.get("_source_container_name")
            or entry.get("container_name")
            or ""
        )
        if any(
            keyword in name for keyword in ("主界面", "主页面", "首页", "大厅", "入口")
        ):
            priority = 0
        elif not any(
            keyword in name for keyword in ("弹窗", "详情", "结算", "说明")
        ):
            priority = 1
        else:
            priority = 2
        candidates.append((priority, ui_id))
    if candidates:
        _, ui_id = min(candidates, key=lambda candidate: candidate[0])
        if ui_id not in existing_ui_ids:
            dispatch.append(
                "await ac.callUI({\n"
                "  name: 'entry_ui_1',\n"
                f"  uiId: {json.dumps(ui_id, ensure_ascii=False)},\n"
                "});"
            )

    existing_plot_targets = {
        _normalize_plot_path(match.group("literal")[1:-1])
        for match in JUMP_PLOT_PROPERTY.finditer(code)
    }
    for entry in secondary_story_files:
        plot_path = story_paths.get(id(entry))
        if not plot_path:
            continue
        aliases = _story_path_aliases([entry], story_paths)
        if aliases & existing_plot_targets:
            continue
        dispatch.append(
            "await ac.jump({\n"
            f"  plot: {json.dumps(plot_path, ensure_ascii=False)},\n"
            "});"
        )

    if not dispatch:
        return code
    prefix = f"{code.rstrip()}\n\n" if code.strip() else ""
    return prefix + "\n\n".join(dispatch)


def _run_case(
    page: Page,
    context: BrowserContext,
    case: dict[str, Any],
    manifest: dict[str, Any],
    diagnostics: dict[str, list[str]],
    phase: dict[str, Any],
) -> tuple[str, str, str, int | None, int | None, int, int | None]:
    existing_norm = case.get("score_norm")
    score_norm = (
        int(existing_norm)
        if _is_valid_manual_score(existing_norm)
        else _calculate_norm_score(case)
    )
    if case["config_error"]:
        snapshot = json.dumps(
            {"status": "not_run", "reason": case["config_error"]},
            ensure_ascii=False,
        )
        return "报错", case["config_error"], snapshot, None, None, score_norm, None

    config = case["config"]
    case_tag = _case_id_tag(case["case_id"])
    warnings: list[str] = []
    preview_page = None
    score_runnable = None
    score_coverage = None
    total_score = None
    final_vars_snapshot = json.dumps(
        {"status": "not_captured", "reason": "预览或测试动作未完成"},
        ensure_ascii=False,
    )
    try:
        _dismiss_case_dialogs(page)
        _wait_for_editor_idle(page)
        story_files = [
            entry
            for entry in config["files"]
            if entry.get("root_type") == "剧情"
        ]
        ui_files = [
            entry
            for entry in config["files"]
            if str(entry.get("root_type") or "").strip() == "UI"
        ]
        if not story_files and not ui_files:
            raise ValueError("parsed_config 中没有剧情脚本或 UI 文件，无法启动测试")
        entry_story_file = _select_entry_story_file(story_files, ui_files)
        for entry in story_files:
            entry.setdefault("_source_file_name", str(entry.get("file_name") or ""))
            entry.setdefault("_source_sub_folder", str(entry.get("sub_folder") or ""))
        secondary_story_files = [
            entry for entry in story_files if entry is not entry_story_file
        ]
        variable_names = {
            match.group("dot") or match.group("bracket")
            for entry in config["files"]
            for match in CASE_VARIABLE_REFERENCE.finditer(
                str(entry.get("code") or "")
            )
        }
        _create_variables(
            page,
            config["variables"],
            variable_names,
            manifest,
            _string_assignment_names(config["files"]),
            _consumable_fixture_values(config["files"]),
            case["case_id"],
            warnings,
        )

        created_story_paths: dict[int, str] = {}
        for entry in secondary_story_files:
            prefixed_name = _case_prefixed_script_name(
                case_tag,
                str(entry.get("file_name") or ""),
            )
            entry["file_name"] = _unique_script_file_name(
                page,
                "剧情",
                prefixed_name,
            )
            actual_path = _create_script_file(page, entry, None, manifest)
            created_story_paths[id(entry)] = actual_path

        case_plot_paths = _story_path_map(story_files, created_story_paths)
        if entry_story_file is not None:
            for alias in _story_path_aliases([entry_story_file]):
                case_plot_paths.setdefault(alias, alias)

        ui_ids: dict[str, str] = {}
        ui_names: dict[str, str] = {}
        for entry in ui_files:
            container_name = entry.get("container_name")
            if not isinstance(container_name, str) or not container_name:
                raise ValueError("UI 文件缺少 container_name")
            entry.setdefault("_source_container_name", container_name)
            if container_name in ui_names:
                raise ValueError(f"UI 文件的容器名称重复，无法唯一映射 ID：{container_name!r}")
            actual_name, ui_id = _create_ui_container(
                page,
                context,
                manifest,
                set(ui_ids.values()),
            )
            for name in (container_name, actual_name):
                if name in ui_ids and ui_ids[name] != ui_id:
                    raise RuntimeError(f"UI 容器名称冲突，无法安全映射 ID：{name!r}")
            ui_names[container_name] = actual_name
            ui_ids[container_name] = ui_id
            ui_ids[actual_name] = ui_id
            entry["container_name"] = ui_names[container_name]
        print(f"UI ID 映射：{json.dumps(ui_ids, ensure_ascii=False)}", flush=True)

        case_ui_ids = set(ui_ids.values())
        function_code_parts = []
        for entry in config["files"]:
            if entry.get("root_type") != "函数":
                continue
            code = _prepare_case_code(
                str(entry.get("code") or ""),
                ui_ids,
                case_ui_ids,
                case_plot_paths,
                warnings,
            )
            if code.strip():
                function_code_parts.append(code.strip())
        function_code = "\n\n".join(function_code_parts)

        for entry in ui_files:
            self_ui_id = ui_ids.get(str(entry.get("container_name") or ""))
            code = _prepare_case_code(
                str(entry.get("code") or ""),
                ui_ids,
                case_ui_ids,
                case_plot_paths,
                warnings,
                self_ui_id,
            )
            ui_function_code_parts = []
            for function_entry in config["files"]:
                if function_entry.get("root_type") != "函数":
                    continue
                ui_function_code = _prepare_case_code(
                    str(function_entry.get("code") or ""),
                    ui_ids,
                    case_ui_ids,
                    case_plot_paths,
                    warnings,
                    self_ui_id,
                )
                if ui_function_code.strip():
                    ui_function_code_parts.append(ui_function_code.strip())
            if ui_function_code_parts:
                ui_function_code = "\n\n".join(ui_function_code_parts)
                code = f"{ui_function_code}\n\n{code}"
            if self_ui_id is None:
                raise RuntimeError(f"UI 容器 {entry['container_name']!r} 缺少 ID")
            _create_ui_file(page, context, entry, code, self_ui_id)
            _return_to_story_tab(page)

        for entry in secondary_story_files:
            code = _prepare_case_code(
                str(entry.get("code") or ""),
                ui_ids,
                case_ui_ids,
                case_plot_paths,
                warnings,
            )
            if function_code:
                code = f"{function_code}\n\n{code}"
            _edit_script_file(page, entry, code)

        if entry_story_file is None:
            entry_story_file = {
                "root_type": "剧情",
                "sub_folder": "",
                "container_name": "",
                "file_name": _unique_script_file_name(
                    page,
                    "剧情",
                    f"entry_{case_tag}.js",
                ),
                "_is_auto_entry": True,
            }
        else:
            prefixed_name = _case_prefixed_script_name(
                case_tag,
                str(entry_story_file.get("file_name") or ""),
            )
            entry_story_file["file_name"] = _unique_script_file_name(
                page,
                "剧情",
                prefixed_name,
            )

        entry_path = _create_script_file(
            page,
            entry_story_file,
            None,
            manifest,
        )
        created_story_paths[id(entry_story_file)] = entry_path
        case_plot_paths = _story_path_map(story_files, created_story_paths)
        if entry_story_file.get("_is_auto_entry"):
            case_plot_paths.update(
                {
                    alias: alias
                    for alias in _story_path_aliases([entry_story_file])
                }
            )

        entry_code = ""
        if not entry_story_file.get("_is_auto_entry"):
            entry_code = _prepare_case_code(
                str(entry_story_file.get("code") or ""),
                ui_ids,
                case_ui_ids,
                case_plot_paths,
                warnings,
            )
        entry_code = _append_missing_entry_dispatch(
            entry_code,
            ui_files,
            ui_ids,
            secondary_story_files,
            created_story_paths,
        )
        if function_code and not entry_story_file.get("_is_auto_entry"):
            entry_code = f"{function_code}\n\n{entry_code}"
        if not entry_code.strip():
            raise RuntimeError("入口剧情文件没有可执行代码或调度指令")
        _edit_script_file(page, entry_story_file, entry_code)
        target_story_file = entry_story_file

        for values in diagnostics.values():
            values.clear()
        for open_page in context.pages:
            try:
                open_page.evaluate("window.__autoVerifyRedErrors = []")
            except PlaywrightError:
                pass
        phase["name"] = "preview"
        preview_page = _run_preview(page, target_story_file)
        score_runnable, score_coverage = _prompt_manual_scores(case["case_id"])
        total_score = score_runnable + score_coverage + score_norm
        final_vars_snapshot = _capture_final_vars_snapshot(preview_page)
        _save_verification_screenshot(preview_page, case["case_id"])
        phase["name"] = "actions"

        errors = []
        errors.extend(f"pageerror: {value}" for value in diagnostics["page_errors"])
        errors.extend(f"console.error: {value}" for value in diagnostics["console_errors"])
        errors.extend(f"dialog: {value}" for value in diagnostics["dialogs"])
        errors.extend(f"红字报错: {value}" for value in _collect_red_overlays(context))
        log_lines = list(errors)
        log_lines.extend(
            f"非阻断 pageerror: {value}"
            for value in diagnostics["non_fatal_page_errors"]
        )
        log_lines.extend(
            f"非阻断代码预处理告警: {warning}"
            for warning in warnings
        )
        log_lines.extend(
            f"非阻断 console.error: {value}"
            for value in diagnostics["non_fatal_console_errors"]
        )
        status = "报错" if errors else "通过"
        if status == "报错":
            screenshot = _screenshot(preview_page, case["case_id"])
            log_lines.append(f"截图：{screenshot}")
        if preview_page is not page and not preview_page.is_closed():
            preview_page.close()
        return (
            status,
            "\n".join(log_lines),
            final_vars_snapshot,
            score_runnable,
            score_coverage,
            score_norm,
            total_score,
        )
    except Exception as exc:
        phase["name"] = "actions"
        message = f"{type(exc).__name__}: {exc}"
        if warnings:
            message += "\n" + "\n".join(warnings)
        try:
            screenshot = _screenshot(preview_page or page, case["case_id"])
            message = f"{message}\n截图：{screenshot}"
        except PlaywrightError as screenshot_error:
            message = f"{message}\n截图失败：{screenshot_error}"
        if preview_page is not None and preview_page is not page and not preview_page.is_closed():
            preview_page.close()
        return (
            "报错",
            message,
            final_vars_snapshot,
            score_runnable,
            score_coverage,
            score_norm,
            total_score,
        )


def run(
    workbook_path: Path,
    output_path: Path,
    limit: int | None,
    headless: bool,
    project_url_override: str | None,
    start_from: str | None = None,
    only_failed: bool = False,
) -> int:
    workbook_source = output_path if output_path.is_file() else workbook_path
    workbook = load_workbook(workbook_source)
    try:
        sheet, headers, cases = _read_cases(workbook, None, start_from)
        cases = _select_only_failed_cases(cases)
        if limit is not None:
            if limit < 1:
                raise ValueError("--limit 必须大于 0")
            cases = cases[:limit]
        for header in (
            "editor_run_status",
            "runtime_error_log",
            "final_vars_snapshot",
            "score_runnable",
            "score_coverage",
            "score_norm",
            "total_score",
        ):
            if header not in headers:
                headers[header] = sheet.max_column + 1
                sheet.cell(1, headers[header], header)
        empty_config_cases = [
            case
            for case in cases
            if case["config_error"] == "parsed_config 为空"
        ]
        for case in empty_config_cases:
            row_number = case["row_number"]
            sheet.cell(row_number, headers["score_runnable"], 1)
            sheet.cell(row_number, headers["score_coverage"], 1)
            sheet.cell(row_number, headers["editor_run_status"], "报错")
            sheet.cell(
                row_number,
                headers["runtime_error_log"],
                "parsed_config 为空",
            )
        if empty_config_cases:
            cases = [
                case
                for case in cases
                if case["config_error"] != "parsed_config 为空"
            ]
            _save_report(workbook, output_path)

        if not cases:
            print("No unscored cases need running.")
            return 0

        PROFILE_DIR.mkdir(parents=True, exist_ok=True)
        project_url = _load_project_url(project_url_override)
        if headless:
            raise ValueError("三维半自动评分需要可见浏览器，不能使用 --headless")

        diagnostics: dict[str, list[str]] = {
            "page_errors": [],
            "non_fatal_page_errors": [],
            "console_errors": [],
            "non_fatal_console_errors": [],
            "dialogs": [],
        }
        phase: dict[str, Any] = {"name": "idle"}
        with sync_playwright() as playwright:
            context = playwright.chromium.launch_persistent_context(
                user_data_dir=str(PROFILE_DIR),
                headless=headless,
                viewport={"width": 1440, "height": 900},
            )
            try:
                context.add_init_script(OVERLAY_OBSERVER)
                page, resolved_project_url = _open_editor(context, project_url)
                page.evaluate(OVERLAY_OBSERVER)
                if project_url is None or project_url_override:
                    _save_json(PROJECT_FILE, {"project_url": resolved_project_url})
                _attach_diagnostics(context, diagnostics, phase, page)
                manifest = _manifest_for_project(resolved_project_url)
                _save_json(MANIFEST_FILE, manifest)

                for index, case in enumerate(cases, start=1):
                    print(f"[{index}/{len(cases)}] Case {case['case_id']}", flush=True)
                    (
                        status,
                        error_log,
                        final_vars_snapshot,
                        score_runnable,
                        score_coverage,
                        score_norm,
                        total_score,
                    ) = _run_case(
                        page,
                        context,
                        case,
                        manifest,
                        diagnostics,
                        phase,
                    )
                    if (
                        not _is_valid_manual_score(score_runnable)
                        and _is_valid_manual_score(case.get("score_runnable"))
                    ):
                        score_runnable = case["score_runnable"]
                        score_coverage = case.get("score_coverage")
                        total_score = case.get("total_score")
                    sheet.cell(case["row_number"], headers["editor_run_status"], status)
                    sheet.cell(case["row_number"], headers["runtime_error_log"], error_log or "")
                    sheet.cell(
                        case["row_number"],
                        headers["final_vars_snapshot"],
                        final_vars_snapshot,
                    )
                    sheet.cell(
                        case["row_number"],
                        headers["score_runnable"],
                        score_runnable,
                    )
                    sheet.cell(
                        case["row_number"],
                        headers["score_coverage"],
                        score_coverage,
                    )
                    if (
                        case.get("score_norm") is None
                        or str(case["score_norm"]).strip() == ""
                    ):
                        sheet.cell(
                            case["row_number"],
                            headers["score_norm"],
                            score_norm,
                        )
                    sheet.cell(
                        case["row_number"],
                        headers["total_score"],
                        total_score,
                    )
                    _save_report(workbook, output_path)
                    if status == "报错":
                        print(
                            f"{case['case_id']}: {status}\n{error_log or '无详细错误信息'}",
                            file=sys.stderr,
                            flush=True,
                        )
                    else:
                        print(f"{case['case_id']}: {status}", flush=True)
                print(f"Results saved to {output_path}")
            finally:
                context.close()
        return len(cases)
    finally:
        workbook.close()


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    parser = argparse.ArgumentParser(description="易次元编辑器三维半自动验收")
    parser.add_argument(
        "--workbook",
        type=Path,
        default=Path(__file__).with_name("eval_results_v2_parsed.xlsx"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).with_name("eval_results_v2_scored.xlsx"),
    )
    parser.add_argument("--limit", type=int, help="仅处理前 N 条 Case")
    parser.add_argument("--start-from", help="从指定 case_id 开始，前面的结果从已有输出表保留")
    parser.add_argument(
        "--only-failed",
        action="store_true",
        help="从输出工作簿续跑（默认跳过所有已有评分的用例）",
    )
    parser.add_argument("--headless", action="store_true", help="无头运行；首次登录/选项目时不可用")
    parser.add_argument("--project-url", help="覆盖已保存的测试作品编辑器 URL")
    args = parser.parse_args()
    try:
        run(
            args.workbook,
            args.output,
            args.limit,
            args.headless,
            args.project_url,
            args.start_from,
            args.only_failed,
        )
    except (OSError, RuntimeError, ValueError, PlaywrightError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
