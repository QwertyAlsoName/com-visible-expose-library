# com-visible-expose-library

用于将 .NET 计算函数暴露给 VBA 和 Excel 宏的 COM 互操作库。基于 C# 和 .NET Framework 4.5 构建，支持 64 位 Windows，可通过 COM 早期绑定或晚期绑定方式调用。

## 命名空间

`Wang.VbaLibrary`

## 类

### `VbaHelper`（ProgId：`cvl`）

COM 入口点，继承自 `DotNetCalc` 并实现 `IVbaHelper` 接口。

| 方法 | 说明 |
|------|------|
| `Hello()` | 返回字符串 `"Hello"`，用于验证 COM 注册是否成功。 |
| `Sgr(double waterViscosity)` | 继承自 `DotNetCalc`（见下方）。 |

### `DotNetCalc`

包含计算方法的基类。

| 方法 | 说明 |
|------|------|
| `Sgr(double waterViscosity)` | 占位实现，返回水黏度值的两倍。 |

**`Sgr` 参数说明：**

| 参数 | 单位 | 说明 |
|------|------|------|
| `waterViscosity` | cP | 地层水黏度 |

## 环境要求

- Windows x64
- .NET Framework 4.5 或更高版本
- 管理员权限（用于 COM 注册）

## 构建

在 Visual Studio 或 JetBrains Rider 中打开 `com-visible-expose-library.sln`，选择 **Release** 配置进行构建。程序集使用 `key_a.pfx` 进行强名称签名。Debug 配置会自动注册 COM 互操作（`RegisterForComInterop = true`）。

## 注册

构建完成后以管理员身份运行以下命令：

```bat
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe "path\to\cvl.dll" /tlb /codebase
```

注销命令：

```bat
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe /u "path\to\cvl.dll"
```

> 注意：由于本项目目标平台为 x64，请使用 `Framework64` 目录下的 RegAsm.exe。

## 在 VBA 中使用

```vba
Dim obj As Object
Set obj = CreateObject("cvl")

MsgBox obj.Hello()        ' 输出 "Hello"
MsgBox obj.Sgr(5)         ' 输出 10
```

## 项目结构

```
com-visible-expose-library.sln
com-visible-expose-library/
  Main.cs                  — COM 类（VbaHelper、DotNetCalc）
  Properties/
    AssemblyInfo.cs
```

## 版权

© 王心月 2019。保留所有权利。商标所有人：王心月
