from collections import OrderedDict
from copy import deepcopy
from threading import Lock


class PreviewCache:
    def __init__(self, capacity=32):
        if capacity < 1:
            raise ValueError("缓存容量须为正数")
        self.capacity = capacity
        self.entries = OrderedDict()
        self.lock = Lock()

    def get(self, key):
        with self.lock:
            if key in self.entries:
                self.entries.move_to_end(key)
                return deepcopy(self.entries[key])

    def put(self, key, page):
        with self.lock:
            self.entries[key] = deepcopy(page)
            self.entries.move_to_end(key)
            while len(self.entries) > self.capacity:
                self.entries.popitem(last=False)

    def invalidate(self, file_id):
        with self.lock:
            for key in list(self.entries):
                if key[0] == file_id:
                    del self.entries[key]
