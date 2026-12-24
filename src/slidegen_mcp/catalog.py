"""Tool registry & token-efficient catalog mode (ppt_describe, ppt_run, ppt_run_steps)."""

from __future__ import annotations

import inspect
import re
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

from slidegen_mcp.core.errors import SlideGenError

_REF_RE = re.compile(r"^\$(prev|\d+)\.([A-Za-z0-9_.\[\]]+)$")


@dataclass
class ToolSpec:
    name: str
    category: str
    description: str
    fn: Callable[..., Any]
    mutating: bool = False

    def describe(self) -> dict[str, Any]:
        sig = inspect.signature(self.fn)
        params: dict[str, Any] = {}
        for pname, param in sig.parameters.items():
            ann = (
                str(param.annotation) if param.annotation is not inspect.Parameter.empty else "Any"
            )
            entry: dict[str, Any] = {
                "type": ann,
                "required": param.default is inspect.Parameter.empty,
            }
            if param.default is not inspect.Parameter.empty:
                entry["default"] = param.default
            params[pname] = entry
        return {
            "name": self.name,
            "category": self.category,
            "description": self.description,
            "mutating": self.mutating,
            "params": params,
        }


def _resolve_ref(value: Any, results: list[dict[str, Any]]) -> Any:
    if isinstance(value, str):
        m = _REF_RE.match(value)
        if m:
            which, path = m.group(1), m.group(2)
            idx = len(results) - 1 if which == "prev" else int(which) - 1
            if 0 <= idx < len(results):
                cur: Any = results[idx]
                for part in path.split("."):
                    if isinstance(cur, dict) and part in cur:
                        cur = cur[part]
                    else:
                        return value
                return cur
    elif isinstance(value, dict):
        return {k: _resolve_ref(v, results) for k, v in value.items()}
    elif isinstance(value, list):
        return [_resolve_ref(v, results) for v in value]
    return value


class ToolCatalog:
    def __init__(self) -> None:
        self._tools: dict[str, ToolSpec] = {}

    def register(
        self,
        name: str,
        fn: Callable[..., Any],
        *,
        category: str,
        description: str,
        mutating: bool = False,
    ) -> None:
        self._tools[name] = ToolSpec(
            name=name, category=category, description=description, fn=fn, mutating=mutating
        )

    def all_specs(self) -> list[ToolSpec]:
        return list(self._tools.values())

    def describe(self, names: list[str] | None = None) -> dict[str, Any]:
        if not names:
            return {
                "tool_count": len(self._tools),
                "tools": [
                    {
                        "name": t.name,
                        "category": t.category,
                        "summary": t.description.splitlines()[0],
                    }
                    for t in sorted(self._tools.values(), key=lambda x: (x.category, x.name))
                ],
            }
        found = {}
        missing = []
        for n in names:
            if n in self._tools:
                found[n] = self._tools[n].describe()
            else:
                missing.append(n)
        out: dict[str, Any] = {"tools": found}
        if missing:
            out["unknown"] = missing
        return out

    def run(self, tool: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        if tool not in self._tools:
            return {
                "error": f"Unknown tool '{tool}'.",
                "hint": "Call ppt_describe() to list all tools.",
            }
        spec = self._tools[tool]
        try:
            result = spec.fn(**(params or {}))
            if isinstance(result, dict):
                return result
            return {"result": result}
        except SlideGenError as exc:
            return exc.to_dict()
        except Exception as exc:  # noqa: BLE001 — tool boundary must return structured JSON error
            return {"error": str(exc), "tool": tool, "code": type(exc).__name__}

    def run_steps(
        self,
        steps: list[dict[str, Any]],
        *,
        defaults: dict[str, Any] | None = None,
        start_from: int = 1,
    ) -> dict[str, Any]:
        """Run multiple tools sequentially in one round-trip with $prev / $N references."""
        results: list[dict[str, Any]] = []
        defaults = defaults or {}
        for i, step in enumerate(steps, start=1):
            if i < start_from:
                results.append({"skipped": True, "step": i})
                continue
            tool_name = step.get("tool", "")
            raw_params = dict(step.get("params") or {})
            if tool_name in self._tools:
                sig = inspect.signature(self._tools[tool_name].fn)
                for dk, dv in defaults.items():
                    if dk in sig.parameters and dk not in raw_params:
                        raw_params[dk] = dv
            resolved = _resolve_ref(raw_params, results)
            res = self.run(tool_name, resolved)
            if "error" in res:
                return {
                    "ok": False,
                    "failed_step": i,
                    "resume_from": i,
                    "tool": tool_name,
                    "error": res,
                    "completed_steps": results,
                }
            results.append(res)
        return {"ok": True, "step_count": len(results), "results": results}
