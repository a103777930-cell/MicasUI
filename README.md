# MicasUI

Micas Networks 内部使用的 Office 模板转换工具。将 Word、Excel 和 PowerPoint 文件拖入同一个离线页面，即可按文件类型套用对应模板，下载可继续编辑的副本。

**[打开发布文件 MicasUI.html](dist/MicasUI.html)**　·　[版本记录](CHANGELOG.md)

## 如何分发和使用

1. 维护者在上面的文件页面点击 **Download raw file**，只将下载的 `MicasUI.html` 发给获准使用模板的同事。
2. 同事先将文件保存到本机，在 macOS 或 Windows 上使用新版 Chrome 或 Edge 打开。使用者无需访问仓库、登录账号或安装 Python。
3. 选择模板年份，默认使用电脑当前年份，也可自定义四位年份。拖入一个或多个文件，必要时点击文件旁的齿轮调整设置。
4. 点击 **开始转换**。单份文件会直接下载，多份成功转换的文件会打包为 ZIP。保留源文件，交付前在 Office 中复核。

页面在浏览器本地处理文档，无需服务器，不调用 AI 接口。源文档中的外部链接仍可能在 Office 打开文档时由 Office 处理。

## 转换范围

| 文件 | 套用内容 | 需要复核 |
| --- | --- | --- |
| PowerPoint `.pptx` | 导入 Micas 16∶9 母版，匹配封面、单栏、双栏和致谢页 | 复杂图形、背景、动画和非标准页面尺寸 |
| Word `.docx` | 加入封面与版权页，应用常用标题和正文样式，默认保留已有页眉页脚 | 原有封面、分页、字体和目录 |
| Excel `.xlsx` | 在业务表前插入封面，保留原表，提供修订记录及版本和日期公式 | 依赖工作表顺序的公式，新封面状态 Draft 和密级 C |

年份选项用于更新模板标识，正文中的业务日期和修订记录不做全局替换。每次最多 30 份文件，单个文件不超过 120 MB，总计不超过 300 MB。旧格式、加密、含宏、带数字签名或受保护的文档，请在获得相应权限后先另存为普通可编辑副本。

## 维护入口

| 位置 | 用途 |
| --- | --- |
| [dist/MicasUI.html](dist/MicasUI.html) | 交给同事的离线单文件，内含页面、代码和模板所需资源 |
| [templates](templates) | 三份原始 Office 模板，统一文件名，内容保持原样 |
| [src/slides.js](src/slides.js) · [src/word.js](src/word.js) · [src/excel.js](src/excel.js) | 各格式的转换规则 |
| [src/base.js](src/base.js) | 文件类型校验、ZIP 和 Office XML 读写 |
| [src/page.html](src/page.html) · [src/style.css](src/style.css) · [src/ui.js](src/ui.js) | 页面、样式、年份和批量导出 |
| [assets](assets) | 模板预览图，使用演示内容 |
| [build.py](build.py) · [tests](tests) | 生成离线文件和检查发布内容 |

## 从源码重新生成

仅维护者需要此步骤。使用 Python 3.12，在仓库根目录执行以下命令。Windows 可将 `python` 换为 `py`，macOS 可使用 `python3`。

```sh
python -m pip install -r requirements.txt
python build.py
python -m unittest discover -s tests -v
```

构建脚本会重新生成 `dist/MicasUI.html`。测试会检查内置资源、源码与发布版的一致性以及页面的离线设置。更换模板时，应同步核对母版版式编号、Word 样式及图片引用、Excel 封面单元格和预览图，再用示例文档测试三种格式、批量下载和换年份后的结果。

## 版本与权限

仓库保持私有，用于维护源码、公司模板和正式版本。已发出的 HTML 可以被复制或编辑，也不会自动升级。更新规则或模板后，重新构建并将新版发给同事。仅更改输出年份时无需重新发布。

请勿把业务输入文件、客户文档、转换结果或访问凭据提交到仓库。
