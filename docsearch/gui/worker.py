from concurrent.futures import ThreadPoolExecutor
from queue import SimpleQueue, Empty


class Worker:
    """Only the Tk thread submits and dispatches callbacks."""
    def __init__(self, root):
        self.root = root
        self.pool = ThreadPoolExecutor(max_workers=3)
        self.serial = {}
        self.pending = {}
        self.queue = SimpleQueue()
        self.timer = root.after(30,self.poll)

    def invalidate(self, channel):
        self.serial[channel] = self.serial.get(channel,0) + 1
        future = self.pending.pop(channel,None)
        if future:
            future.cancel()

    def submit(self, channel, task, success, error):
        self.invalidate(channel)
        token = self.serial[channel]
        future = self.pool.submit(task)
        self.pending[channel] = future
        future.add_done_callback(lambda done: self.queue.put((channel,token,done,success,error)))

    def poll(self):
        try:
            while True:
                channel,token,future,success,error = self.queue.get_nowait()
                if self.serial[channel] != token:
                    continue
                self.pending.pop(channel,None)
                try:
                    result = future.result()
                except Exception as exc:
                    error(exc)
                else:
                    success(result)
        except Empty:
            pass
        finally:
            self.timer = self.root.after(30,self.poll)

    def close(self):
        self.root.after_cancel(self.timer)
        self.pool.shutdown(wait=False,cancel_futures=True)
