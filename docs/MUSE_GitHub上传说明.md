# 给 MUSE：上传到 GitHub 的操作说明

这个文件夹已经整理成可直接建仓库的形式，请上传整个文件夹：

`C:\Users\WEIMINGYU\Desktop\deepseek\看题版工作流_GitHub_20261229`

## 上传前检查（必须）

1. 确认没有密钥文件：不要有 `config.json`、`.env`、`*.key`。
2. 搜索真实 key（示例里的占位符不算）：

   ```powershell
   Get-ChildItem -Recurse -File |
     Select-String -Pattern 'sk-[0-9a-fA-F]{20,}'
   ```

   有结果就停下来告诉我，不要提交。

3. 确认没有 `_out/`、`__pycache__/` 等生成物。
4. 确认仓库根目录有：`README.md`、`流水线.py`、`run_pipeline.py`、`requirements.txt`、`docs/`、`示例科目/`、`新科目模板/`。

## 上传步骤（Windows PowerShell 或 Git Bash）

```powershell
cd "C:\Users\WEIMINGYU\Desktop\deepseek\看题版工作流_GitHub_20261229"
git init
git add .
git status
git commit -m "feat: 看题版三点讲解工作流（原理/解题步骤/易错点）"
git branch -M main
```

在 GitHub 上新建一个**空仓库**，然后：

```powershell
git remote add origin https://github.com/<你的账号>/<仓库名>.git
git push -u origin main
```

## 注意

- 先在 GitHub 建空仓库（不要勾选自动生成 README），如果已经有提交，用 `git pull --rebase origin main` 再 push，不要强推覆盖。
- `.gitignore` 已忽略 `config.json`、`_out/`、`__pycache__/`、原始 `.xlsx/.xls/.docx/.pptx`（示例/模板题库除外）、非样板 `.html`。
- `docs/samples/` 里的电机样板 HTML/JSON 来自课程资料，**是否公开请先问魏明宇确认版权**；如果不想公开，删掉 `docs/samples/` 再提交，或把仓库设为私有。
- 不要改动 `流水线.py` 的内容；如果发现路径或脚本报错，原样告诉我。
- 上传完成后，把仓库地址发给魏明宇。
