main.js, manifest.xml, ribbon.xml, wps-auto.sh, handlers/, utils/, polling.test.cjs
macOS WPS 加载项与处理器入口目录。
一旦这里的结构发生变化，请务必更新我... 就像重新标记领地一样。

轮询请求被中止或未收到结束事件时，加载项会丢弃旧请求并重试，无需重新打开文档。
从仓库根目录运行 `node --test wps-claude-assistant/polling.test.cjs`，
可模拟连接中断和恢复，不需要启动 WPS。