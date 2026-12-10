from time import time

import pandas as pd
from tqdm import tqdm

import settings
from intro import intro
from letopisec import Letopisec


def main():
    intro()

    letopisec = Letopisec(settings.DB_PATH)
    letopisec.init_db()

    start = time()
    records = list(tqdm(letopisec.collect(settings.DATADIR), desc="Сбор метаинформации"))
    letopisec.save(records)

    df = pd.DataFrame(letopisec.fetch_all())
    print(df)

    print(f"Итого обработано: {len(records)} файлов.")
    print(f"Время работы: {time() - start} секунд.")

    letopisec.close()


if __name__ == "__main__":
    main()
