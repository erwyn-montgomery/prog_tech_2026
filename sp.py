from time import perf_counter

from tqdm import tqdm

import settings
from intro import intro
from letopisets import Letopisets
from vseved import Vseved


def main():
    intro()
    start = perf_counter()
    files = Vseved().provedi(settings.DATADIR)
    letopisets = Letopisets(settings.DATABASE)
    try:
        count = letopisets.rebuild(tqdm(files, unit="файл"))
    except OSError as exc:
        raise SystemExit(f"Не удалось обойти каталог: {exc}") from exc
    print(f"Итого обработано: {count} файлов.")
    print(f"Время работы: {perf_counter() - start:.2f} секунд.")


if __name__ == "__main__":
    main()
