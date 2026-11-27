# 代码质量检查报告（T130）

日期：2026-11-27
范围：全部代码质量检查 + 缺陷修复。

## 一、静态检查

| 项 | 结果 |
|---|---|
| Python 编译（`py_compile` app.py + tests/*.py） | ✅ 全过 |
| PowerShell 语法解析（31 个 .ps1，`Parser::ParseFile`） | ✅ 0 错误 |
| 未使用导入（AST 分析） | ✅ 无 |
| TODO/FIXME/XXX/HACK/注释掉的死代码 | ✅ 无 |
| bare except / 宽泛异常 | ✅ 无（异常均有具体类型 + `# pragma: no cover` 标记） |

## 二、发现并修复的缺陷

通过 AST 分析 + 子代理代码审查，识别出 8 处真实健壮性缺陷，全部修复：

### 高严重度

| # | 缺陷 | 修复 |
|---|---|---|
| 1 | `_run_chain_worker` 无整体异常保护，守护线程异常死亡后 UI 永久卡死（`self.running` 不复位、控件永久禁用） | 加顶层 `try/except`，兜底调用 `_finish_chain_after` 交回主线程结算 |
| 2 | 三处 `subprocess.run` 无 timeout，Excel 挂起则永久阻塞 | 新增 `_run_subprocess_with_timeout`（Popen + `communicate(timeout=1800)`），超时 kill 并报错 |

### 中严重度

| # | 缺陷 | 修复 |
|---|---|---|
| 3 | `destroy()` 不终止在途子进程，留下孤儿 PowerShell/Excel 进程 | 子进程句柄登记进 `_active_subprocesses`（带锁），`destroy()` 里 `_terminate_active_subprocesses()` 统一 terminate/kill |
| 4 | `_run_chain_worker` 两处 `self.after` 无 try/except（窗口关闭时抛异常） | 抽出 `_finish_chain_after`，带 `_closing` 守卫 + `try/except (tk.TclError, RuntimeError)` 兜底 |
| 5 | 单方案路径线程创建无 try/except（与并行/链路径不一致） | 补 `try/except`，失败时 `_schedule_finish` 复位 busy 态 |

### 低严重度

| # | 缺陷 | 修复 |
|---|---|---|
| 6 | `_finish` / `_finish_parallel` 对脚本回传的 `output` 直接 `Path().resolve()` 无防护 | 加 `try/except (OSError, ValueError)`，非法路径不中断结算 |
| 7 | `_run_chain_worker` 里 `int(rowsWritten or 0)` 遇到非数值直接抛 ValueError | 新增 `_rows_written_or_zero` 安全转 int |
| 9 | `_finish_chain` EAN 不足时文案称「输出已保留」却把 `last_output` 置 None，按钮不可用 | EAN 不足时把 `last_output` 设为 `final_output`，「打开输出位置」按钮可用 |

（第 8 条「`_finish_parallel` 只按最后完成任务决定是否弹日志」经评估属轻微 UX 逻辑、非功能 bug，且改动风险大于收益，本轮**未改**，仅记录。）

## 三、修复后的验证

| 项 | 结果 |
|---|---|
| 全量单元测试 | **157/157 OK**（含更新 2 个 mock 测试 + 1 个行为断言） |
| `verify_path_settings.py` | 9/9 OK |
| `verify_ui_integration.py` | 8/8 OK |
| `e2e_t101_floating_windows` | PASS |
| `probe_ui_tier_a` | 38/38 |
| 真实子进程调用 smoke | `_run_subprocess_with_timeout` 跑真实映射 returncode=0，句柄正确回收 |

## 四、测试代码同步

由于缺陷 2/3 的修复把 `subprocess.run` 改为 `subprocess.Popen`，8 处测试的 mock 点需同步调整：

- `tests/test_ui_layout.py`：6 处 `patch("app.subprocess.run")` → `patch("app.subprocess.Popen")`，新增 `_fake_popen` helper；
- `tests/test_chain_flow.py`：2 处同样调整；`test_finish_chain_shows_ean_shortage_message` 的 `last_output` 断言随缺陷 9 修复更新（`None` → `final_output`）。

## 五、说明

- 代码库整体质量已很高（异常处理规范、无死代码、无硬编码路径），本轮发现的多是「极端异常路径下的健壮性」问题，非正常使用路径的 bug。
- 缺陷 8（日志自动弹出时机）为低风险 UX 一致性，未改；缺陷 9 的修复涉及 UI 语义，已同步更新对应测试。
