# gh-downloader
本工具用于加速下载 GitHub 项目的 Release 发布文件。输入 GitHub 项目根链接后，软件会自动索引项目的 Release 版本列表，展示每个版本对应的可下载文件及官方 SHA-256 校验值；支持从 MirrorHub 更新代理源、多线程并行代理测速，并按测速结果加权执行**多线程分段下载、断点续传与 SHA-256 完整性校验。
