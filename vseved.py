import os


class Vseved:
    def provedi(self, dir_path):
        for root, dirs, files in os.walk(dir_path):
            for f in files:
                yield os.path.join(root, f)
