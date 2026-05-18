# AI 公式转 Word

这是一个本地网页工具，用来把 AI 回答中残留的 LaTeX 公式格式转换成 Word 原生公式。

## 使用方法

1. 双击 `run.bat`，或在当前目录运行：

   ```powershell
   py app.py
   ```

2. 浏览器打开：

   ```text
   http://127.0.0.1:8765
   ```

3. 粘贴含有 `$...$` 或 `$$...$$` 的内容，点击“导出 Word 文档”。

生成的 `.docx` 用 Word 打开后，公式会是 Word 可编辑的公式对象。

## 依赖

本机需要能运行：

```powershell
pandoc --version
```

当前电脑已经检测到 Pandoc 3.8.3，可以直接使用。
