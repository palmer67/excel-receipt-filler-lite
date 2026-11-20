# 参与贡献

这是个内部工具，代码量不大，欢迎提 issue 和 PR。几条约定先说一下。

## 最重要的：不要提交客户数据

仓库里**不得出现**真实客户名称、银行账号、开户行行号、真实回单模板、客户明细 Excel。

- 需要举例时，用 `examples/demo/` 里的虚构样本，或自己造「合成测试公司 01」这类名字
- `portable_templates/`、`空表输出/`、`_analysis/` 已在 `.gitignore` 中排除
- 提交前请自查一遍：

```powershell
git diff --cached --name-only
# 逐个确认：模板 xlsx、数据 xlsx、含公司名的 json 都不该出现在里面
```

一旦把客户数据推到远端，即使后续删除，历史里仍然存在。

## 开发环境

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements-test.txt   # 只跑测试
# 或用 requirements.txt 装全量，可跑 OCR
```

## 提交前跑测试

```powershell
.\.venv\Scripts\python.exe -m pytest -q
```

73 项测试应当全绿。新增功能请补对应测试，尤其是边界情况（空值、超长文本、金额为 0）。

## 代码风格

- 4 空格缩进，UTF-8，文件结尾留一个换行（见 `.editorconfig`）
- 注释写「为什么」，不写「是什么」。代码本身说明做什么
- 不引入新依赖除非确有必要——这个工具要在离线机器上跑，依赖越多包越大
- 修改导出相关逻辑时，注意 `set_value()` 只写值不碰样式这条约束

## 改模板相关代码时

模板系统有几个反直觉的地方，改动前先读 [docs/architecture.md](docs/architecture.md)：

- 付款人/收款人不是独立字段，由方向推导
- 合并单元格只能写左上角
- 图片必须在打印区域内，否则导出时被静默裁掉
- `autofit` 字段会改字号，其他字段不能碰

## 提交信息

用一句话说清做了什么，中英文都行：

```
修复长公司名被整档缩小的问题
```

不必严格遵循 Conventional Commits，但请避免「update」「fix bug」这类没有信息量的描述。
