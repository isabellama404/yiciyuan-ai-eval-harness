import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from openpyxl import load_workbook


ROOT_TYPES = {"UI", "函数", "剧情"}
UI_FOLDERS = {"系统UI", "高级UI界面", "对话框", "APP专属组件"}
SCOPES = {"普通", "永久"}
DATA_TYPES = {"数值", "字符"}
ASSIGN_MODES = {"固定", "随机"}


def load_environment() -> None:
    configured_path = os.getenv("PARSE_ENV_FILE") or os.getenv("EVAL_ENV_FILE")
    if configured_path:
        env_paths = [Path(configured_path)]
    else:
        env_paths = [Path(__file__).with_name(".env"), Path(__file__).with_name("v1.env")]

    for env_path in env_paths:
        if not env_path.is_absolute():
            env_path = Path(__file__).resolve().parent / env_path
        if not env_path.is_file():
            if configured_path:
                raise FileNotFoundError(f"指定的环境文件不存在：{env_path}")
            continue

        with env_path.open("r", encoding="utf-8-sig") as env_file:
            for line_number, line in enumerate(env_file, start=1):
                stripped = line.strip()
                if not stripped or stripped.startswith("#"):
                    continue
                if stripped.startswith("export "):
                    stripped = stripped[7:].lstrip()
                if "=" not in stripped:
                    continue

                name, value = stripped.split("=", 1)
                name = name.strip()
                if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name):
                    raise ValueError(f"{env_path}:{line_number}: 无效的环境变量名")
                value = value.strip()
                quoted_value = re.fullmatch(r"""(['"])(.*)\1(?:\s+#.*)?""", value)
                if quoted_value:
                    quote, value = quoted_value.groups()
                    if quote == '"':
                        escapes = {"\\": "\\", '"': '"', "n": "\n", "r": "\r", "t": "\t"}
                        value = re.sub(
                            r'\\([\\\"nrt])',
                            lambda match: escapes[match.group(1)],
                            value,
                        )
                else:
                    value = re.sub(r"\s+#.*$", "", value).rstrip()
                os.environ.setdefault(name, value)


load_environment()

API_KEY = os.getenv("ZHIPU_API_KEY") or os.getenv("GLM_API_KEY") or os.getenv("JUDGE_API_KEY", "")
BASE_URL = os.getenv(
    "ZHIPU_BASE_URL",
    os.getenv("JUDGE_BASE_URL", "https://open.bigmodel.cn/api/paas/v4"),
).rstrip("/")
MODEL = os.getenv("ZHIPU_MODEL", os.getenv("JUDGE_MODEL", "glm-4-flash"))

SYSTEM_PROMPT = """你是易次元编辑器项目结构解析器。根据给出的 prompt 和 final_code，返回严格符合下方结构的 JSON 对象，不要输出 Markdown 或额外文本。
{
  "files": [
    {
      "root_type": "UI|函数|剧情",
      "sub_folder": "字符串",
      "container_name": "字符串",
      "file_name": "字符串",
      "source_block": 1
    }
  ],
  "variables": [
    {
      "scope": "普通|永久",
      "group": "默认分组",
      "name": "变量名",
      "data_type": "数值|字符",
      "assign_mode": "固定|随机|",
      "value": "初始值",
      "directory": "全部",
      "remark": "说明"
    }
  ],
  "arrays": [
    {
      "scope": "普通|永久",
      "name": "数组名",
      "data_type": "数值|字符",
      "max_rows": 10,
      "rows": [
        {"assign_mode": "固定|随机|", "value": "初始值", "remark": "说明"}
      ]
    }
  ],
  "test_actions": [
    {
      "action": "click",
      "target": "按钮可见文案或控件名",
      "x": 640,
      "y": 360
    }
  ]
}

规则：
1. 每个 source block 对应一个文件。files 中每个文件必须引用一个且仅一个 source_block；所有 source block 必须各引用一次。JSON 只输出结构元数据，files 项只能用 source_block 引用代码块；绝不输出代码原文、代码片段或 source_text，也不要在任何其他字段复述或改写代码。
2. root_type 只能为 UI、函数、剧情。UI 的 sub_folder 只能为 系统UI、高级UI界面、对话框、APP专属组件；代码路径中的“主菜单”“主场景”等自建目录不能作为 sub_folder，常规自建界面必须归入 高级UI界面。只有明确属于引擎系统设置/存档等系统界面时才选 系统UI。UI 的 container_name 是界面名，file_name 是分页名；未明确指定分页名时必须使用 分页1，不要把代码路径里的 .js 文件名当分页名。UI 不得使用自定义 sub_folder。
3. 函数和剧情的 sub_folder 是文件夹路径，可以为空；file_name 是脚本文件名。container_name 填空字符串。
4. 只提取 prompt 或代码中明确使用/描述的编辑器变量和数组，不要把临时局部变量当作编辑器变量。资源 ID（如 $立绘资源）以及注释中对资源 ID、图片/音频素材的说明不是变量，除非代码明确通过 ac.var 或变量配置标记声明它。变量/数组 scope 默认 普通，变量 group 默认 默认分组，directory 默认 全部。data_type 只能为 数值或字符；数值 assign_mode 默认 固定、value 默认字符串 "0"；字符 assign_mode 必须为空字符串、value 默认空字符串。remark 不确定时填空字符串。
5. 数组 max_rows 为正整数，默认 10；rows 仅列出明确的初始行，没有则为空数组。数组行 assign_mode/value/remark 遵循对应类型的默认规则。
6. 文件路径注释可用于识别文件类型和名称；代码块只用于识别，输出中不得复制代码，后续由程序按 source_block 原样回填。
7. test_actions 按执行顺序提取 prompt 明确要求的 UI 点击/触屏动作，以及 final_code 中具有明确点击回调的交互控件（例如 ac.createOption 的 onTouchEnded 回调会调用 ac.callUI/jump、推进状态或修改变量）。空回调或没有交互回调的控件不生成动作；不要把编辑器操作当作测试动作。
8. 每个 test_actions 项只能是点击动作。target 尽量使用对应 UI 控件的可见文案或控件名；若代码中能明确找到该控件 pos 坐标，也填写 x/y（易次元画布坐标，范围 x=0..1280、y=0..720）。没有可靠坐标时 x/y 填 null；若没有可靠文案但有明确坐标，target 填空字符串。不得猜测目标、动作顺序或坐标。
9. files、variables、arrays、test_actions 四个键都必须存在；没有对应内容时返回空数组。"""


def _extract_code_blocks(final_code: str) -> list[list[str]]:
    lines = final_code.splitlines(keepends=True)
    fenced = any(re.match(r"^\s*```", line) for line in lines)
    if not fenced:
        return [lines] if lines else []

    blocks: list[list[str]] = []
    current: list[str] | None = None
    for line in lines:
        if re.match(r"^\s*```", line):
            if current is None:
                current = []
            else:
                if current:
                    blocks.append(current)
                current = None
        elif current is not None:
            current.append(line)
    if current is not None:
        raise ValueError("final_code 包含未闭合的 Markdown 代码围栏")
    path_marker = re.compile(r"^\s*(?:(?://|#|/\*+|\*|<!--)\s*)?文件路径\s*[:：]")
    split_blocks: list[list[str]] = []
    for block in blocks:
        markers = [index for index, line in enumerate(block) if path_marker.search(line)]
        if len(markers) <= 1:
            split_blocks.append(block)
            continue
        starts = [0, *markers[1:]]
        ends = [*markers[1:], len(block)]
        split_blocks.extend(block[start:end] for start, end in zip(starts, ends))
    return split_blocks


def _numbered_source(blocks: list[list[str]]) -> str:
    sections = []
    for block_number, lines in enumerate(blocks, start=1):
        body = []
        for line_number, line in enumerate(lines, start=1):
            body.append(f"{line_number:04d}: {line.rstrip(chr(13) + chr(10))}")
        sections.append(f"[BLOCK {block_number}]\n" + "\n".join(body))
    return "\n\n".join(sections)


def _call_model(prompt: str, blocks: list[list[str]]) -> dict[str, Any]:
    if not API_KEY:
        raise RuntimeError("未配置 ZHIPU_API_KEY、GLM_API_KEY 或 JUDGE_API_KEY")

    payload = {
        "model": MODEL,
        "temperature": 0,
        "max_tokens": 4096,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": (
                    "请解析此评测项。prompt 仅作为识别变量/数组的自然语言上下文；"
                    "代码只用于分析，每个代码块必须通过 source_block 引用；"
                    "files 中只返回元数据和 source_block，禁止输出任何代码原文。\n"
                    f"prompt:\n{prompt}\n\n"
                    f"代码块总数：{len(blocks)}\n"
                    f"带行号的 final_code：\n{_numbered_source(blocks)}"
                ),
            },
        ],
    }
    for attempt in range(3):
        request_payload = payload
        if attempt:
            request_payload = {
                **payload,
                "messages": [
                    *payload["messages"],
                    {
                        "role": "user",
                        "content": (
                            "上一轮响应无法解析为完整 JSON。请重新生成完整、严格有效的 JSON 对象，"
                            "不要输出 Markdown 或代码原文，并确保所有字符串正确转义、对象完整闭合。"
                        ),
                    },
                ],
            }
        request = Request(
            f"{BASE_URL}/chat/completions",
            data=json.dumps(request_payload, ensure_ascii=False).encode("utf-8"),
            headers={
                "Authorization": f"Bearer {API_KEY}",
                "Content-Type": "application/json",
            },
            method="POST",
        )
        try:
            with urlopen(request, timeout=180) as response:
                api_result = json.loads(response.read().decode("utf-8"))
        except HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")
            raise RuntimeError(f"智谱 API 请求失败（HTTP {exc.code}）：{detail}") from exc
        except URLError as exc:
            raise RuntimeError(f"智谱 API 网络请求失败：{exc.reason}") from exc
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            if attempt < 2:
                continue
            raise RuntimeError("智谱 API 连续 3 次返回无效 JSON 响应") from exc

        try:
            content = api_result["choices"][0]["message"]["content"]
            if not isinstance(content, str):
                raise TypeError("message content must be text")
            parsed = json.loads(content)
        except json.JSONDecodeError as exc:
            if attempt < 2:
                continue
            raise RuntimeError(
                f"智谱模型响应连续 3 次不是有效的 JSON 对象：{exc.msg}（位置 {exc.pos}）"
            ) from exc
        except (KeyError, IndexError, TypeError) as exc:
            raise RuntimeError("智谱模型响应不是有效的 JSON 对象") from exc
        if not isinstance(parsed, dict):
            raise RuntimeError("智谱模型响应顶层必须是 JSON 对象")
        return parsed
    raise RuntimeError("智谱模型连续返回无效 JSON")


def _required_text(item: dict[str, Any], key: str, default: str = "") -> str:
    value = item.get(key, default)
    if not isinstance(value, str):
        raise ValueError(f"{key} 必须是字符串")
    return value.strip()


def _normalize_scope(item: dict[str, Any]) -> str:
    scope = _required_text(item, "scope", "普通")
    if scope not in SCOPES:
        raise ValueError(f"scope 值无效：{scope!r}")
    return scope


def _normalize_data_type(item: dict[str, Any]) -> str:
    data_type = _required_text(item, "data_type", "数值")
    if data_type not in DATA_TYPES:
        raise ValueError(f"data_type 值无效：{data_type!r}")
    return data_type


def _normalize_value(value: Any, default: str) -> str:
    if value is None:
        return default
    if isinstance(value, str):
        return value
    if isinstance(value, (int, float, bool)):
        return str(value)
    raise ValueError("value 必须是标量")


def _normalize_assign_mode(value: Any, data_type: str) -> str:
    if data_type == "字符":
        return ""
    mode = value or "固定"
    if not isinstance(mode, str) or mode not in ASSIGN_MODES:
        raise ValueError(f"assign_mode 值无效：{mode!r}")
    return mode


def _normalize_variables(value: Any) -> list[dict[str, str]]:
    if not isinstance(value, list):
        raise ValueError("variables 必须是数组")
    result = []
    for item in value:
        if not isinstance(item, dict):
            raise ValueError("variables 项必须是对象")
        data_type = _normalize_data_type(item)
        name = _required_text(item, "name")
        if not name:
            raise ValueError("变量 name 不能为空")
        result.append(
            {
                "scope": _normalize_scope(item),
                "group": _required_text(item, "group", "默认分组") or "默认分组",
                "name": name,
                "data_type": data_type,
                "assign_mode": _normalize_assign_mode(item.get("assign_mode"), data_type),
                "value": _normalize_value(item.get("value"), "0" if data_type == "数值" else ""),
                "directory": _required_text(item, "directory", "全部") or "全部",
                "remark": _required_text(item, "remark"),
            }
        )
    return result


def _normalize_arrays(value: Any) -> list[dict[str, Any]]:
    if not isinstance(value, list):
        raise ValueError("arrays 必须是数组")
    result = []
    for item in value:
        if not isinstance(item, dict):
            raise ValueError("arrays 项必须是对象")
        data_type = _normalize_data_type(item)
        name = _required_text(item, "name")
        if not name:
            raise ValueError("数组 name 不能为空")
        max_rows = item.get("max_rows", 10)
        if isinstance(max_rows, bool) or not isinstance(max_rows, int) or max_rows < 1:
            raise ValueError("数组 max_rows 必须是正整数")
        rows = item.get("rows", [])
        if not isinstance(rows, list):
            raise ValueError("数组 rows 必须是数组")
        normalized_rows = []
        for row in rows:
            if not isinstance(row, dict):
                raise ValueError("数组 rows 项必须是对象")
            normalized_rows.append(
                {
                    "assign_mode": _normalize_assign_mode(row.get("assign_mode"), data_type),
                    "value": _normalize_value(
                        row.get("value"),
                        "0" if data_type == "数值" else "",
                    ),
                    "remark": _required_text(row, "remark"),
                }
            )
        result.append(
            {
                "scope": _normalize_scope(item),
                "name": name,
                "data_type": data_type,
                "max_rows": max_rows,
                "rows": normalized_rows,
            }
        )
    return result


def _normalize_test_actions(value: Any) -> list[dict[str, Any]]:
    if not isinstance(value, list):
        raise ValueError("test_actions 必须是数组")
    result = []
    for item in value:
        if not isinstance(item, dict):
            raise ValueError("test_actions 项必须是对象")
        action = _required_text(item, "action")
        if action != "click":
            raise ValueError(f"不支持的 test_actions 动作：{action!r}")
        target = _required_text(item, "target")
        x = item.get("x")
        y = item.get("y")
        if (x is None) != (y is None):
            raise ValueError("test_actions 的 x 和 y 必须同时提供或同时为空")
        if x is None and not target:
            raise ValueError("test_actions 点击项必须提供 target 或 x/y 坐标")
        if x is not None:
            for coordinate, name, maximum in ((x, "x", 1280), (y, "y", 720)):
                if (
                    isinstance(coordinate, bool)
                    or not isinstance(coordinate, (int, float))
                    or not 0 <= coordinate <= maximum
                ):
                    raise ValueError(f"test_actions 的 {name} 必须在 0..{maximum} 范围内")
        result.append({"action": action, "target": target, "x": x, "y": y})
    return result


def _assemble_files(
    value: Any,
    blocks: list[list[str]],
    prompt: str,
) -> list[dict[str, str]]:
    if not isinstance(value, list):
        raise ValueError("files 必须是数组")
    covered = [0] * len(blocks)
    files = []
    for item in value:
        if not isinstance(item, dict):
            raise ValueError("files 项必须是对象")
        root_type = _required_text(item, "root_type")
        if root_type not in ROOT_TYPES:
            print(f"警告：忽略不支持的文件类型 {root_type!r}", file=sys.stderr, flush=True)
            continue
        sub_folder = _required_text(item, "sub_folder")
        container_name = _required_text(item, "container_name")
        file_name = (
            ""
            if root_type in {"函数", "剧情"} and item.get("file_name") is None
            else _required_text(item, "file_name")
        )
        block_number = item.get("source_block")
        if isinstance(block_number, bool) or not isinstance(block_number, int):
            raise ValueError("每个 files 项必须提供整数 source_block")
        if not 1 <= block_number <= len(blocks):
            raise ValueError(f"source_block 超出范围：{block_number}")
        covered[block_number - 1] += 1
        code = "".join(blocks[block_number - 1])

        if root_type == "UI":
            if sub_folder not in UI_FOLDERS:
                sub_folder = "高级UI界面"
            context = f"{prompt}\n{code}"
            if sub_folder == "系统UI" and not re.search(
                r"系统(?:UI|界面|设置|菜单)|存档|读档|system\s*ui",
                context,
                re.IGNORECASE,
            ):
                sub_folder = "高级UI界面"
            if not container_name:
                path_match = re.search(r"文件路径\s*[:：]\s*([^\s*]+)", code)
                if path_match:
                    container_name = Path(path_match.group(1).replace("\\", "/")).stem
                if not container_name:
                    container_name = "新建UI"
            if not file_name or file_name.lower().endswith(".js"):
                file_name = "分页1"
        else:
            if container_name:
                raise ValueError("函数/剧情 container_name 必须为空")
            if not file_name:
                file_name = f"未命名{root_type}.js"
        files.append(
            {
                "root_type": root_type,
                "sub_folder": sub_folder,
                "container_name": container_name,
                "file_name": file_name,
                "code": code,
            }
        )

    uncovered = [block_index + 1 for block_index, count in enumerate(covered) if count == 0]
    duplicated = [block_index + 1 for block_index, count in enumerate(covered) if count > 1]
    if duplicated:
        raise ValueError(
            f"代码块引用未能无损覆盖（未引用={uncovered[:10]}，重复={duplicated[:10]}）"
        )
    if uncovered:
        print(
            f"警告：未引用的代码块 {uncovered} 已跳过，不会保存到文件列表",
            file=sys.stderr,
            flush=True,
        )
    return files


def parse_output(prompt: str, final_code: str) -> dict[str, Any]:
    blocks = _extract_code_blocks(final_code)
    response = _call_model(prompt, blocks)
    missing = {"files", "variables", "arrays", "test_actions"} - response.keys()
    if missing:
        raise ValueError(f"模型响应缺少字段：{', '.join(sorted(missing))}")
    return {
        "files": _assemble_files(response["files"], blocks, prompt),
        "variables": _normalize_variables(response["variables"]),
        "arrays": _normalize_arrays(response["arrays"]),
        "test_actions": _normalize_test_actions(response["test_actions"]),
    }


def _save_workbook(workbook: Any, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_name(f".{output_path.name}.tmp")
    try:
        workbook.save(temporary_path)
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def run(input_path: Path, output_path: Path | None, limit: int | None, preview: bool) -> int:
    if not preview and output_path is None:
        raise ValueError("非预览模式必须指定 output_path")
    workbook_path = (
        output_path
        if not preview and output_path is not None and output_path.is_file()
        else input_path
    )
    workbook = load_workbook(workbook_path)
    sheet = workbook.active
    headers = {
        cell.value: cell.column
        for cell in sheet[1]
        if isinstance(cell.value, str)
    }
    if "final_code" not in headers:
        workbook.close()
        raise ValueError("工作表缺少 final_code 列")
    if "parsed_config" in headers:
        parsed_column = headers["parsed_config"]
    else:
        parsed_column = sheet.max_column + 1
        sheet.cell(1, parsed_column, "parsed_config")

    rows = list(range(2, sheet.max_row + 1))
    if limit is not None:
        if limit < 1:
            workbook.close()
            raise ValueError("--limit 必须大于 0")
        rows = rows[:limit]
    if not rows:
        workbook.close()
        raise ValueError("工作表中没有评测数据行")

    prompt_column = headers.get("prompt")
    case_column = headers.get("case_id")
    status_column = headers.get("parse_status")
    if not preview and status_column is None:
        status_column = sheet.max_column + 1
        sheet.cell(1, status_column, "parse_status")
    rows_to_process = [
        row_number
        for row_number in rows
        if preview
        or status_column is None
        or sheet.cell(row_number, status_column).value != "PARSED"
    ]
    parsed_results = []
    error_column = headers.get("parse_error")
    try:
        for index, row_number in enumerate(rows_to_process, start=1):
            case_id = (
                sheet.cell(row_number, case_column).value if case_column else row_number - 1
            )
            prompt = sheet.cell(row_number, prompt_column).value if prompt_column else ""
            final_code = sheet.cell(row_number, headers["final_code"]).value
            if final_code is None or (
                isinstance(final_code, str) and not final_code.strip()
            ):
                result = (row_number, case_id, None, "", "SKIPPED_EMPTY")
                print(
                    f"[{index}/{len(rows_to_process)}] Skipping {case_id}: SKIPPED_EMPTY",
                    flush=True,
                )
            elif not isinstance(final_code, str):
                error = "final_code 必须是文本"
                print(f"Parse failed for {case_id}: {error}", file=sys.stderr, flush=True)
                result = (row_number, case_id, None, error, "PARSE_ERROR")
            else:
                print(f"[{index}/{len(rows_to_process)}] Parsing {case_id}...", flush=True)
                try:
                    parsed = parse_output(str(prompt or ""), final_code)
                except (RuntimeError, ValueError, TimeoutError, OSError) as exc:
                    error = str(exc)
                    print(f"Parse failed for {case_id}: {error}", file=sys.stderr, flush=True)
                    result = (row_number, case_id, None, error, "PARSE_ERROR")
                else:
                    result = (row_number, case_id, parsed, "", "PARSED")

            parsed_results.append(result)
            _, _, parsed, error, status = result
            if preview:
                if status == "PARSED":
                    print(f"\n===== {case_id} parsed_config =====")
                    print(json.dumps(parsed, ensure_ascii=False, indent=2))
                else:
                    print(f"\n===== {case_id} {status} =====")
                    if error:
                        print(error)
            else:
                if error and error_column is None:
                    error_column = sheet.max_column + 1
                    sheet.cell(1, error_column, "parse_error")
                cell = sheet.cell(row_number, parsed_column)
                if parsed is None:
                    cell.value = None
                else:
                    cell.value = json.dumps(parsed, ensure_ascii=False, separators=(",", ":"))
                    cell.data_type = "s"
                if error_column is not None:
                    sheet.cell(row_number, error_column).value = error or None
                sheet.cell(row_number, status_column, status)
                _save_workbook(workbook, output_path)

        if not preview:
            failed_results = [result for result in parsed_results if result[4] == "PARSE_ERROR"]
            skipped_count = sum(result[4] == "SKIPPED_EMPTY" for result in parsed_results)
            print(
                f"Done: processed {len(parsed_results)} rows; "
                f"{len(failed_results)} parse errors; {skipped_count} skipped empty; "
                f"wrote {output_path}"
            )
        else:
            print(f"Preview complete: parsed {len(parsed_results)} rows; workbook not modified.")
    finally:
        workbook.close()
    return len(parsed_results)


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    parser = argparse.ArgumentParser(description="解析评测工作簿中的 final_code 为易次元配置 JSON")
    parser.add_argument(
        "--input",
        type=Path,
        default=Path(__file__).with_name("eval_results_v2.xlsx"),
    )
    parser.add_argument("--output", type=Path, help="输出工作簿；默认在输入文件名后添加 _parsed")
    parser.add_argument("--limit", type=int, help="仅处理前 N 条数据")
    parser.add_argument("--preview", action="store_true", help="只打印解析结果，不写入工作簿")
    args = parser.parse_args()

    output_path = args.output
    if output_path is None and not args.preview:
        output_path = args.input.with_name(f"{args.input.stem}_parsed{args.input.suffix}")
    try:
        run(args.input, output_path, args.limit, args.preview)
    except (OSError, RuntimeError, ValueError) as exc:
        if hasattr(sys.stderr, "reconfigure"):
            sys.stderr.reconfigure(errors="backslashreplace")
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
