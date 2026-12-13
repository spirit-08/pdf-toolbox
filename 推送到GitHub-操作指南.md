# 把项目传到 GitHub —— 傻瓜操作指南

> 好消息：这台电脑上的准备工作我已经全部做好了（Git 初始化、黑名单、项目说明、快照）。
> 你现在只需要做两件事：**①在网页上建一个空仓库**；**②复制粘贴 2 行命令**。
> 全程不用懂 git 原理，照着点、照着贴就行。

---

## 第一步：在 GitHub 网页上建一个空仓库

1. 浏览器打开 https://github.com 并**登录你的账号**。
2. 点右上角 **「+」** 号（头像旁边）→ 选 **「New repository」**（新建仓库）。
3. 填表单：
   - **Repository name（仓库名）**：填个英文名字，比如 `pdf-toolbox`（只能用字母、数字、横线，别用中文）。
   - **Description（描述，可选）**：随便写一句，比如 `A Windows PDF toolbox built with tkinter`。
   - **Public / Private**：选 **Public**（别人能看到）或 **Private**（只有你自己看）——按你喜好，小白建议先选 Private 练手。
   - ⚠️ **下面三个复选框都不要勾**（不要勾 "Add a README"、".gitignore"、"license"）！因为仓库要保持**完全空白**，我们本地已经有这些文件了。勾了会冲突。
4. 点绿色按钮 **「Create repository」**。
5. 建好后页面会显示一段命令，先别管它，回到这里看第二步。

记一下你刚才填的**仓库名**，下一步要用。

---

## 第二步：把本地项目连上去并推送

1. 打开这个项目文件夹：`C:\Users\PC\Desktop\导航小程序\PDF2WordRevive`
2. 在文件夹空白处 **按住 Shift + 鼠标右键** → 选 **「在终端中打开」**（或"在此处打开 PowerShell 窗口"）。
   - 会弹出一个黑/蓝色的命令行窗口，光标停在路径后面。
3. 依次**复制下面两行命令**，粘贴进去，每行粘完按一次回车：

**第 1 行**（把 `你的用户名` 和 `仓库名` 换成你自己的，比如 `https://github.com/zhangsan/pdf-toolbox.git`）：

```
git remote add origin https://github.com/你的用户名/仓库名.git
```

**第 2 行**（推送）：

```
git push -u origin master
```

4. 回车后可能弹出一个 GitHub 登录窗口（让你授权/登录），按提示登录你的账号即可。
   - 如果没弹登录窗口，而是报 `Authentication failed`，看下面"常见问题"第 ② 条。
5. 看到一串 `Writing objects... 100%` 之类的输出，最后没有红色报错，就成功了！

---

## 第三步：验证

刷新你刚才建的 GitHub 仓库页面，应该能看到：`pdf_editor.py`、`README.md`、`.gitignore` 等文件都传上去了。🎉

---

## 常见问题（小白踩坑合集）

### ① 第 1 行命令报错 `fatal: remote origin already exists`
说明之前连过。换这条：
```
git remote set-url origin https://github.com/你的用户名/仓库名.git
```
然后再执行第 2 行 push。

### ② push 时报 `Authentication failed` / 要输入密码
GitHub 早已**不允许用账号密码**推送，要用"个人访问令牌"（Personal Access Token）。如果你没弹登录窗，按这个来：

1. 打开 https://github.com → 头像 → **Settings** → 最底部 **Developer settings** → **Personal access tokens** → **Tokens (classic)** → **Generate new token (classic)**。
2. 随便起个名字（如 `pdftool`），勾选 **repo** 这一项（展开后勾全选），拉到底点 **Generate token**。
3. **立刻复制那串 token**（只显示一次，关掉就没了）。
4. 回到命令行重新执行 push，当它问 `Username` 时填你的 GitHub 用户名，问 `Password` 时**粘贴那串 token**（粘贴时屏幕不显示是正常的，直接回车）。

> 更省事的办法：装 GitHub Desktop 软件，登录账号后点几下鼠标就能传，完全不用敲命令。若你更想用这种，告诉我，我给你 Desktop 的图文步骤。

### ③ 分支名报 `master` / `main` 不对
如果你的推送报 `src refspec main does not match` 之类，把第 2 行换成：
```
git push -u origin HEAD:main
```

### ④ 传上去发现 exe 也在里面
不应该——我已经写好 `.gitignore` 排除了 `dist/` 和 `venv_pack/`（那俩加起来 1GB 多，exe 单文件 145MB 超 GitHub 限制）。如果你按我的步骤走，这两个目录不会被传。真发现传了，先别慌，告诉我。

---

## 附：以后改了代码，怎么再传一次？

以后你改了 `pdf_editor.py` 想更新到 GitHub，只需在那个文件夹的命令行里敲 3 行：

```
git add -A
git commit -m "说明这次改了啥"
git push
```

就这三行，简单吧。

---

## 我已经帮你做好的（不用你操心）

- ✅ Git 仓库已初始化
- ✅ `.gitignore` 黑名单已写好（排除了 venv_pack、dist、AI 私有文件等）
- ✅ `README.md` 项目说明已写好
- ✅ 第一个快照已拍好（commit `e8f3e26`）：包含 10 个文件
- ✅ Git 提交身份已配置

**你只差"建空仓库 + 贴两行命令"这一步了。**
