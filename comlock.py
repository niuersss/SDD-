"""把 Word / Visio 的 COM 自动化串行化。

DispatchEx 每次会新起一个实例，但多人并发时 Office 仍可能互相抢占、
弹模态框或卡死；用一个进程级可重入锁把 COM 段串起来会稳很多。
用法： with comlock.LOCK: ...
"""
import threading

LOCK = threading.RLock()
