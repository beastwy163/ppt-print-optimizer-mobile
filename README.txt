PPT Print Optimizer Mobile 1.2 - PWA 部署包

1. 备份当前 Mac 项目目录。
2. 将此压缩包内的 index.html、src/main.js、package.json、public 文件夹、scripts 文件夹复制到现有项目根目录（合并文件夹）。
3. 在项目目录运行 npm install，然后 npm run build。
4. 将 dist/ 的所有内容部署到 HTTPS 网站根目录（例如 Cloudflare Pages 或 GitHub Pages 的自定义域名根目录）。本版本假定网站位于域名根路径 /；不支持未经调整的 GitHub Pages 项目子路径。
5. iPhone Safari 打开 HTTPS 网址，分享 -> 添加到主屏幕。
6. 首次联网打开后等待页面资源缓存；之后开启飞行模式，从主屏幕打开并验证离线解析。
7. PDF 使用系统打印/保存流程，iOS 18 主屏幕 PWA 的 window.print 行为可能与 Safari 不同，需要真机测试；如果按钮无响应，请先从 Safari 网页打开测试。

重要：不能直接使用 npx vite 的本地 127.0.0.1 地址让 iPhone 安装离线应用；iPhone 必须通过可访问的 HTTPS 网站首次加载。缓存可能被系统清理，不能保证永久离线可用。转换不上传 PPTX 文件。

Visual in this file was generated with Microsoft Copilot.
