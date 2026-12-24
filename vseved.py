import os


def _raise_walk_error(error):
    raise error


class Vseved:
    def provedi(self, directory):
        for root, _, files in os.walk(directory, onerror=_raise_walk_error):
            for name in files:
                yield os.path.join(root, name)
