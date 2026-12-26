# 学位论文写作

试用版 0.7

让 Codex 或 Claude 按同一套规矩写中文的硕士、博士学位论文。**可以从数据和图写起，也可以修改、润色已有的稿子**，最后交给你排好的 Word。开题报告、中期报告、月报和项目报告也能写。

## 安装

在 Codex 或 Claude Code 里，把下面这句话发给它：

> 帮我装这个 Skill：https://github.com/Leooooooh/chinese-thesis-writing

装好它会跟你打招呼，直接说你要写的东西就行。

## 更新

> 更新这个 Skill：https://github.com/Leooooooh/chinese-thesis-writing

## 自己动手装

| 工具 | 安装 | 更新 |
| --- | --- | --- |
| Codex | 把 `skills/chinese-thesis-writing` 整个文件夹放进用户文件夹的 `.agents/skills/`。没有出现就重启 Codex | 用新的文件夹整个换掉旧的 |
| Claude Code | 依次输入 `/plugin marketplace add Leooooooh/chinese-thesis-writing` 和 `/plugin install chinese-thesis-writing@chinese-thesis-writing` | 在终端里依次运行 `claude plugin marketplace update chinese-thesis-writing` 和 `claude plugin update chinese-thesis-writing@chinese-thesis-writing`，再重新打开 Claude Code |
| Claude 网页版 | 在仓库页面点 Code，再点 Download ZIP，解压以后把 `skills/chinese-thesis-writing` 单独压成 zip，到设置里的 Skills 上传 | 删掉旧的，重新上传 |

## 给 AI 看的

用户把这个链接发给你、要你安装或者更新的，照这里做，不用他动手：

1. 把仓库下载到临时文件夹。用得了 git 的，`git clone --depth 1`；用不了的，下载 `https://github.com/Leooooooh/chinese-thesis-writing/archive/refs/heads/main.zip`。
2. 把 `skills/chinese-thesis-writing` 整个复制到个人 Skill 文件夹：Codex 是 `用户文件夹/.agents/skills/`，Claude Code 是 `用户文件夹/.claude/skills/`。已经用插件方式装过的，用插件命令更新，不得再装一份。
3. 已经有旧的，先移到 Skill 文件夹外面备份，再放新的，不得把新旧文件混在一起。`用户文件夹/.chinese-thesis-writing/` 是用户自己的校名图和声明，不得动。
4. 逐个文件比对，完全一样。读装好的 SKILL.md 最后一行，确认版本。
5. 马上照装好的 SKILL.md 第一节跟用户说话，不等他再开口，说完停下来等他回答。只是更新的，说一句已经更新到哪一版。

## 第一句话

把话说清楚就行，稿子和素材直接拖进对话，或者告诉它放在哪个文件夹：

- 用学位论文写作这个 Skill，用这个文件夹里的数据写我的硕士论文
- 用学位论文写作这个 Skill，帮我润色论文第三章
- 用学位论文写作这个 Skill，写这个月的月报
- 用学位论文写作这个 Skill，按学校的模板写中期报告

它只看你给的文件，改稿子会另存一份，原稿不动。看完以后，简单的事一次问完，每件都带建议；复杂的事一件一件谈，你随便说，它复述一遍，你点头再往下。你说“开始”，它就一口气做完，中途不再打扰你。

**你改一处，它会想到别处。** 换了题目，它把章节也重排给你看；指出一处毛病，全文同样的一起改，再告诉你还动了哪里。别处没有同样的毛病，它也说一声查过了。只想改那一处的，说一声“只改这里”。

**想省额度的，它问快一点还是省一点时，选省一点**，它就一个人做到底，慢一些。

## 工作的过程

```mermaid
flowchart TD
    A["打招呼<br/>问清要写的和素材"] --> B["它准备<br/>看完你给的素材"]
    B --> C["和你定下来<br/>简单的一次问完，复杂的一件一件谈"]
    C -->|你说开始| D["它一口气做完<br/>写、自查、排成 Word"]
    D --> E["交给你<br/>成稿，和要你看的几处。再改也会改全"]
```

## 要知道的几件事

- **这是试用版。** 润色和从素材写学位论文已经走通；月报、中期报告还在试，开题和项目报告还没有试过。
- 学位论文已经在 Windows 和 Word 上从头到尾跑过，还在改进。排出来的 Word 请自己看一遍分页、公式和目录。
- 排 Word 要有 Windows、Word 或 WPS，还有 Python；有公式的要 MathType。缺的它会先告诉你，Python 这些你同意了它才装。没有也能写和改文字。
- 有模板的给它模板。没有模板的，学位论文照自带的西安交通大学硕士论文版式排，其他报告照通用版式排。别的学校要把规定发给它。
- **图分两种。** 有数据的，你同意，它就重画成统一的样式；只有图片的，只裁开和调大小，让图里的字看得清，别的都不动。
- 封面带西安交通大学的校名图。论文最后的声明要用学校发的原文，把学校的模板给它，它放进去。别的学校的，把校名图也一起给它。
- 致谢它不写也不改，你自己写。
- **有组里师兄师姐的学位论文，就给它两三篇，一篇也行。** 摘要、小结、结论这些部分每个组写法不一样，它照着学写法和格式，不抄内容。摘要写多少字这类篇幅照他们的，编号、字体这类版面照学校的，对不上的它列一张表问你。没有给的，用它自带的写法。
- **公式要用 MathType 排。** 这是收费软件，要你自己装好，有的学校买了正版。没有装也能先写，排版之前装好就行。
- 学位论文的绪论要配文献里的图。有原文 PDF 就一起放进来；没有它自己上网去找，找不到的列一张单子给你补。
- 它不编数据和文献。你没有给原始数据的，数字它一个不动，也核不了。
- 交出去以前，数据、引用和结论请自己核一遍。

## 遇到问题

在仓库的 Issues 里写三样：你说的话，它做错的地方，用的是 Codex 还是 Claude。那里谁都看得见，论文内容、姓名和没有发表的数据不要写。

## 许可

代码和文字用 MIT 许可，见 [LICENSE](LICENSE)。**西安交通大学的校徽、校名和校名图归学校所有，不在 MIT 许可范围内**，只供本校学生排学位论文用；用别的学校的，换成自己学校的，见 [NOTICE.md](NOTICE.md)。本项目由个人整理，和学校没有隶属关系。
