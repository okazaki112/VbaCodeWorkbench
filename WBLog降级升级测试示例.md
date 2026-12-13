# WBLog 降级 / 升级往返测试示例

用途：在工作台里完整验证「⇩ 降级原生兼容」与「⇧ 升级回工作台版」两个命令。
配套自动化测试：`scripts/verify_degrade_upgrade.cjs`（25 断言）与 `scripts/verify_degrade_upgrade_ui.cjs`（CDP 7 断言），本示例用于**真机手工复验**。

---

## 一、示例代码（整段复制到 VBE / 工作台的新标准模块，模块名 `modWBLogDegradeDemo`）

```vba
Attribute VB_Name = "modWBLogDegradeDemo"
' ============================================================
' VbaCodeWorkbench —— 降级 / 升级往返测试示例
' 覆盖：全部日志方法(A类) + 门面能力(B类,均为Function赋值式) + 日志内嵌能力调用
' 每个过程各自 Dim wb + Set wb（真实写法，验证多处初始化各自容错）
' ============================================================
Option Explicit

' 场景1：全部日志方法 —— 降级后无工作台走 Debug.Print 兜底
Public Sub Test_AllLogMethods()
    Dim wb As Object
    Set wb = CreateObject("VbaCodeWorkbench.Log")   ' 降级时本行上下自动包 On Error
    wb.Log "普通日志"
    wb.LogDebug "调试: " & Now
    wb.LogInfo "信息: demo"
    wb.LogWarn "警告: 数值偏大"
    wb.LogError "错误: " & Err.Number
    wb.LogFrom "modWBLogDegradeDemo", "来自指定来源"
    wb.LogTable "表格数据占位"
    wb.Clear
End Sub

' 场景2：门面能力(B类,均为Function,必须赋值式调用) —— 降级后无工作台返回占位串，不报错
Public Sub Test_Capabilities()
    Dim wb As Object
    Dim r As String
    Set wb = CreateObject("VbaCodeWorkbench.Log")
    r = wb.Eval("2*3")
    Debug.Print "Eval=" & r
    r = wb.Search("Sub")
    Debug.Print "Search=" & r
    r = wb.Inspect("sample")
    Debug.Print "Inspect=" & r
    r = wb.GotoLine("VBAProject", "modWBLogDegradeDemo", 12)
    Debug.Print "GotoLine=" & r
    r = wb.OpenModule("VBAProject", "modWBLogDegradeDemo")
    Debug.Print "OpenModule=" & r
    ' Call 是 VBA 保留字，若 F5 报语法错可注释下面两行，不影响降级/升级往返验证
    r = wb.Call("Test_AllLogMethods", "[]")
    Debug.Print "Call=" & r
End Sub

' 场景3：日志参数内嵌能力调用 —— 验证 Then 分支占位、Else 分支原样
Public Sub Test_Nested()
    Dim wb As Object
    Set wb = CreateObject("VbaCodeWorkbench.Log")
    wb.LogInfo "结果=" & wb.Eval("10+20")
End Sub

' 主入口：可直接 F5 运行
Public Sub RunDemo()
    Dim wb As Object
    Set wb = CreateObject("VbaCodeWorkbench.Log")
    Test_AllLogMethods
    Test_Capabilities
    Test_Nested
    wb.Log "=== 全部场景执行完毕 ==="
End Sub
```

---

## 二、测试步骤与预期

| 步骤 | 操作 | 预期 |
| --- | --- | --- |
| 1 | 把上面代码整段新建为标准模块 `modWBLogDegradeDemo`，**另存一份原文备份**（用于最后逐字节比对） | 模块建立成功 |
| 2 | 装加载项状态下 F5 运行 `RunDemo` | 日志出现在工作台输出面板（`Ctrl+Shift+O`），不报错 |
| 3 | 工作台执行「⇩ 降级原生兼容」（命令面板 `Ctrl+K` 或编辑器右键） | 代码被改写：`Set wb` 上下多出 `On Error Resume Next` / `On Error GoTo 0`；每个 `wb.Log...` 变成 `If wb Is Nothing Then Debug.Print ... Else wb.Log...`；每个 `r = wb.Eval(...)` 变成 `If wb Is Nothing Then r = "<WB不可用>" Else r = wb.Eval(...)` |
| 4 | 卸载/反注册加载项后 F5 运行 `RunDemo` | 宏**不崩溃**；A 类日志打到 VBE 立即窗口；B 类赋值得到 `"<WB不可用>"` 不报 91/429 |
| 5 | 工作台执行「⇧ 升级回工作台版」 | 代码**逐字节还原**到步骤 1 的原文（含 `Call`、注释、大小写、空格） |
| 6 | 重复步骤 3→5 一次 | 二次降级不再改动、二次升级不再改动（幂等） |

> 严格测「无工作台」场景需临时反注册 COM：当前机器 `CreateObject("VbaCodeWorkbench.Log")` 仍可能返回对象，此时降级代码会走 `Else` 分支（即工作台调用），不会走 `Debug.Print` 兜底，属预期。

---

## 三、降级后代码形态

```vba

' ============================================================
' VbaCodeWorkbench —— 降级 / 升级往返测试示例
' 覆盖：全部日志方法(A类) + 门面能力(B类,均为Function赋值式) + 日志内嵌能力调用
' 每个过程各自 Dim wb + Set wb（真实写法，验证多处初始化各自容错）
' ============================================================
Option Explicit

' 场景1：全部日志方法 —— 降级后无工作台走 Debug.Print 兜底
Public Sub Test_AllLogMethods()
    Dim wb As Object
    On Error Resume Next
    Set wb = CreateObject("VbaCodeWorkbench.Log")   ' 降级时本行上下自动包 On Error
    On Error GoTo 0
    If wb Is Nothing Then Debug.Print "普通日志" Else wb.Log "普通日志"
    If wb Is Nothing Then Debug.Print "[DEBUG] " & ("调试: " & Now) Else wb.LogDebug "调试: " & Now
    If wb Is Nothing Then Debug.Print "[INFO] " & ("信息: demo") Else wb.LogInfo "信息: demo"
    If wb Is Nothing Then Debug.Print "[WARN] " & ("警告: 数值偏大") Else wb.LogWarn "警告: 数值偏大"
    If wb Is Nothing Then Debug.Print "[ERROR] " & ("错误: " & Err.Number) Else wb.LogError "错误: " & Err.Number
    If wb Is Nothing Then Debug.Print "[" & ("modWBLogDegradeDemo") & "] " & ("来自指定来源") Else wb.LogFrom "modWBLogDegradeDemo", "来自指定来源"
    If wb Is Nothing Then Debug.Print "[TABLE] " & ("表格数据占位") Else wb.LogTable "表格数据占位"
    If wb Is Nothing Then Debug.Print "----- WB log cleared -----" Else wb.Clear
End Sub

' 场景2：门面能力(B类,均为Function,必须赋值式调用) —— 降级后无工作台返回占位串，不报错
Public Sub Test_Capabilities()
    Dim wb As Object
    Dim r As String
    On Error Resume Next
    Set wb = CreateObject("VbaCodeWorkbench.Log")
    On Error GoTo 0
    If wb Is Nothing Then r = "<WB不可用>" Else r = wb.Eval("2*3")
    Debug.Print "Eval=" & r
    If wb Is Nothing Then r = "<WB不可用>" Else r = wb.Search("Sub")
    Debug.Print "Search=" & r
    If wb Is Nothing Then r = "<WB不可用>" Else r = wb.Inspect("sample")
    Debug.Print "Inspect=" & r
    If wb Is Nothing Then r = "<WB不可用>" Else r = wb.GotoLine("VBAProject", "modWBLogDegradeDemo", 12)
    Debug.Print "GotoLine=" & r
    If wb Is Nothing Then r = "<WB不可用>" Else r = wb.OpenModule("VBAProject", "modWBLogDegradeDemo")
    Debug.Print "OpenModule=" & r
    ' Call 是 VBA 保留字，若 F5 报语法错可注释下面两行，不影响降级/升级往返验证
    If wb Is Nothing Then r = "<WB不可用>" Else r = wb.Call("Test_AllLogMethods", "[]")
    Debug.Print "Call=" & r
End Sub

' 场景3：日志参数内嵌能力调用 —— 验证 Then 分支占位、Else 分支原样
Public Sub Test_Nested()
    Dim wb As Object
    On Error Resume Next
    Set wb = CreateObject("VbaCodeWorkbench.Log")
    On Error GoTo 0
    If wb Is Nothing Then Debug.Print "[INFO] " & ("结果=" & "<WB不可用>") Else wb.LogInfo "结果=" & wb.Eval("10+20")
End Sub

' 主入口：可直接 F5 运行
Public Sub RunDemo()
    Dim wb As Object
    On Error Resume Next
    Set wb = CreateObject("VbaCodeWorkbench.Log")
    On Error GoTo 0
    Test_AllLogMethods
    Test_Capabilities
    Test_Nested
    If wb Is Nothing Then Debug.Print "=== 全部场景执行完毕 ===" Else wb.Log "=== 全部场景执行完毕 ==="
End Sub


```

---

## 四、人工验证清单（对应自动化断言）

- [x] 每个过程的 `Set wb`（共 4 处）前都有 `On Error Resume Next`、后有 `On Error GoTo 0`（4 处全包，无遗漏）
- [x] 8 个日志方法全部变成 `If wb Is Nothing Then Debug.Print ... Else ...`
- [x] 6 个门面能力（`Eval/Search/Inspect/GotoLine/OpenModule/Call`）独立赋值全部有 `"<WB不可用>"` 占位
- [x] `Test_Nested` 的 Then 分支里看不到 `wb.Eval`（已被占位），Else 分支保留 `wb.Eval("10+20")`
- [x] 无加载项运行 `RunDemo` 全程不崩、无 91/429 弹窗
- [x] 升级后代码与备份**逐字节一致**（建议用 Beyond Compare / WinMerge 对比）
- [x] 二次降级、二次升级均无改动（幂等）


