import main
import urllib.request
import os
import time


def Fmain(path):
    exc = main.Excel(path, True)
    exc.setListrow("A1", "g37")

    save_dir = r'D:\GitHub\Germany\Luxury AI\excel\Daum\einzel'
    if not os.path.exists(save_dir):
        os.makedirs(save_dir)

    i = 1
    for row in exc.listrow:
        image_name_base = str(row[0]).strip()
        for idx, url in enumerate(row[1:], start=1):
            if url and isinstance(url, str) and url.strip():
                # Подготовка имени файла
                if idx == 1:
                    file_name = f"{image_name_base}.jpg"
                else:
                    file_name = f"{image_name_base}_{idx-1}.jpg"

                full_path = os.path.join(save_dir, file_name)
                if os.path.exists(full_path):
                    print(f"Пропущено (уже существует): {file_name}")
                    continue  # переход к следующей ссылке

                # Установка заголовков
                opener = urllib.request.build_opener()
                opener.addheaders = [
                    ('User-Agent', 'Mozilla/5.0 (Windows NT 6.1; WOW64) AppleWebKit/537.36 '
                                   '(KHTML, like Gecko) Chrome/36.0.1941.0 Safari/537.36')
                ]
                urllib.request.install_opener(opener)
                max_retries  = 10
                for attempt in range(max_retries):  # attempt = 0, 1, 2
                    try:
                        urllib.request.urlretrieve(url.strip(), full_path)  # Пытаемся скачать
                        print(f"Файл успешно загружен: {file_name}")
                        break  # Успешно — выходим из цикла
                    except urllib.error.HTTPError as e:
                        if e.code == 502 and attempt < max_retries - 1:
                            print(f"502 ошибка у файла {file_name}, повтор через 2 сек... Попытка {attempt + 1}")
                            time.sleep(2)
                        else:
                            print(f"Ошибка при загрузке {url}: {e}")
                            break

        i += 1