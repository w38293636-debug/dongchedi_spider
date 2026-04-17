# config.py

TARGET_URL = "https://www.dongchedi.com/auto/series/280"   # 改成你要爬的懂车帝链接
HEADLESS = False                                            # False = 显示浏览器
WAIT_MS = 8000                                              # 打开页面后初始等待毫秒数
SCROLL_COUNT = 4                                            # 页面滚动次数
SCROLL_WAIT_MS = 1500                                       # 每次滚动后等待毫秒数
PAGE_TIMEOUT = 60000                                        # 页面加载超时

SAVE_HTML = True
SAVE_JSON = True