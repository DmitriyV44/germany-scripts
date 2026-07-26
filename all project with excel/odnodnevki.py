import os
import re
from collections import defaultdict


def proverka_dyrok_v_final():

    # =========================
    IMAGES_FOLDER = r"D:\GitHub\Germany\Luxury AI\excel\royal kopengagen\final"
    MAX_INDEX = 10
    # =========================

    files_data = defaultdict(lambda: {
        "main": False,
        "subs": set()
    })

    # Регулярки
    main_pattern = re.compile(r"^(.+)$")
    sub_pattern = re.compile(r"^(.+?)_(\d+)$")

    # Сканируем папку
    for filename in os.listdir(IMAGES_FOLDER):

        filepath = os.path.join(IMAGES_FOLDER, filename)

        if not os.path.isfile(filepath):
            continue

        name, ext = os.path.splitext(filename)


        # Проверяем файл с индексом
        sub_match = sub_pattern.match(name)

        if sub_match:
            base_id = sub_match.group(1)
            index = int(sub_match.group(2))

            if 1 <= index <= MAX_INDEX:
                files_data[base_id]["subs"].add(index)

            continue

        # Иначе это главный файл
        files_data[name]["main"] = True


    # =========================
    # ПРОВЕРКИ
    # =========================

    errors = []

    for base_id, data in sorted(files_data.items()):

        main_exists = data["main"]
        subs = sorted(data["subs"])

        # ---------------------------------
        # Есть _1.jpg но нет главного файла
        # ---------------------------------
        if subs and not main_exists:
            errors.append(
                f"[НЕТ ГЛАВНОГО] У '{base_id}' есть дополнительные фото {subs}, "
                f"но отсутствует файл '{base_id}.jpg'"
            )

        # ---------------------------------
        # Проверка пропусков
        # ---------------------------------
        if subs:

            # Например:
            # есть [1,2,4]
            # ожидаем [1,2,3,4]
            max_found = max(subs)

            expected = set(range(1, max_found + 1))
            actual = set(subs)

            missing = sorted(expected - actual)

            if missing:
                errors.append(
                    f"[ПРОПУСК] У '{base_id}' отсутствуют номера {missing}, "
                    f"но существуют более поздние: {subs}"
                )

    # =========================
    # РЕЗУЛЬТАТ
    # =========================

    if not errors:
        print("Ошибок не найдено")
    else:
        print(f"Найдено ошибок: {len(errors)}\n")

        for err in errors:
            print(err)