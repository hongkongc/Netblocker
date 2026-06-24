App Net Blocker V3
==================

主程序：
1. 双击 AppNetBlocker_v3_5.exe，或双击 Start_App_Net_Blocker.bat。
2. 如果之前打开过旧版 AppNetBlocker，请先关闭旧窗口。
3. QQ、微信、游戏等普通软件：拖入 .exe 或快捷方式。成功后，拖放框里会出现对应软件图标卡片和“已阻断 N 个 exe”状态。
4. 如果拖放没有反应，点拖放框右上角的“拖放没反应就点这里选择”。
5. 如果旧版已经留下 QQ 卡片，请在 V3.5 里把同一个 QQ 快捷方式再拖入一次；卡片应从“已阻断 1 个 exe”变成类似“已阻断 29 个 exe”。
6. Chrome/Edge：点击“一键让 Chrome/Edge 上不了网（大叹号）”。这会为 Chrome/Edge 添加防火墙阻断规则，并打开本地大叹号故障页。
7. 再点同一个按钮即可恢复 Chrome/Edge 浏览。

浏览器扩展：
1. 点“打开扩展目录”会打开 browser_extension 文件夹。
2. Chrome 打开 chrome://extensions，Edge 打开 edge://extensions。
3. 打开“开发者模式”。
4. 点击“加载已解压的扩展程序”。
5. 选择本目录下的 browser_extension 文件夹。

紧急恢复：
双击 Restore_All_Network.bat，会删除本工具记录过的阻断规则，并关闭浏览器故障状态。

说明：
- 普通软件窗口内部不会被强行画入叹号。本工具不做进程注入。
- 防火墙按 exe 路径阻断网络。部分应用会有多个 exe 或服务进程，需要分别拖入。
- V3.5 会自动阻断拖入程序所在目录下的相关 exe，并默认关闭正在运行的匹配进程。QQ 被关闭后重新打开，应无法联网。
- V3.5 修复“全部恢复联网”不会恢复浏览器的问题，并把拖放改成 tkinterdnd2 优先、Windows 拖放回退。
- 浏览器一键按钮会硬阻断 Chrome/Edge 网络，并打开本地大叹号页面。扩展是增强项，用于网页导航重定向。
