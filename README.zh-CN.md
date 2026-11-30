# Litchi PPT Tool

[English](README.md) | **简体中文**

**为 SCI 论文配图和科研绘图准备的 PowerPoint 插件，免费、开源。**

在 PPT 里画好图，选中就能导出成期刊要的矢量 PDF / SVG 或高分辨率图片；对齐、布尔运算、样式、矩阵排版、三维效果这些
画图时常用的操作，都放在同一个选项卡里。
其中的 3D 功能（绕物体自身的轴自转、厚度、高度、分层叠放）可以作为 ThreeD Tools 等收费三维插件在这几项上的开源平替。

![插件在 PowerPoint 里的“Litchi”选项卡](docs/ribbon.jpg)

## 功能

| 分组 | 功能 |
| --- | --- |
| 导出 | 把选中的对象导出为 **PDF / SVG**（矢量，文字仍是文字）或 **PNG / JPG**（96 – 600 DPI，DPI 写进文件）；范围刚好包住选中内容；背景透明或纯色；图片保留原图全部像素；不改动原文稿 |
| 对齐 | 对齐、分布；可以以第一个选中的对象为参照；连接线不会被拉断 |
| 旋转 · 层次 · 布尔 | 旋转 90°、翻转；置于顶层 / 底层、上移 / 下移一层；联合、组合、剪除、拆分 |
| 样式 | 填充颜色、轮廓颜色、粗细、虚线、线端类型 |
| 形状与字体 | 匹配圆角、按磅设置圆角半径；按厘米设置宽高、统一大小；可搜索的字体列表、字号 |
| 矩阵 | 矩阵布局：把对象排成几行几列；矩阵裁剪：把一张图切成几行几列 |
| 3D | X / Y / Z 绕物体自身的轴自转（PowerPoint 自带的三维旋转转过之后就不再绕自身的轴）；厚度；高度（显示上、下表面离地面多高）；依次叠放、留间距叠放（分层爆炸图）、统一高度、按高度排前后；组合整体转动 |
| 幻灯片 | 按厘米设置幻灯片尺寸，已有内容等比缩放；连续翻页：编辑视图里像 PDF 一样上下连续滚动（默认关闭） |
| 文件 | PPT 瘦身：压缩图片，另存一份更小的文件 |

每个按钮的悬停提示里有详细说明。中文版 Office 显示中文界面，其他语言的 Office 显示英文界面。

## 安装

要求：Windows，桌面版 PowerPoint（Microsoft 365 或 Office 2019 / 2021 / 2024，32 位、64 位均可），不需要管理员权限。

1. 在 **[最新版 Release](https://github.com/Avopears/litchi-ppt-tool/releases/latest)** 里下载 `Litchi-Setup-<版本号>.exe`。
2. 关闭 PowerPoint，运行安装程序。安装程序没有代码签名，如果 Windows SmartScreen 拦下，点 **更多信息 → 仍要运行**。
3. 打开 PowerPoint，选项卡 **Litchi** 就在“视图”后面。

升级：运行新版安装程序，点“升级”，设置会保留。
卸载：Windows **设置 → 应用 → 安装的应用 → 选区导出 Export Selection for PowerPoint → 卸载**，或者再运行一次安装程序，选“卸载”。

## 从源码编译

不需要 Visual Studio，用 Windows 自带的 C# 编译器（.NET Framework 4）加上已安装的 Office 就够了：

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

生成 `dist\Litchi-Setup-<版本号>.exe`。`tests\run.ps1` 会用本机的 PowerPoint 跑全部测试。

## 许可证

[MIT](LICENSE)
