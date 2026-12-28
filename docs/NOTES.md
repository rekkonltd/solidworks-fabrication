# Заметки по API и отладке

Формат: **симптом → причина → обход**.

## Позднее связывание и `FirstFeature`

- **Симптом (потенциальный):** при управлении SolidWorks через
  `win32com.client.dynamic` вызовы вида `IModelDoc2.FirstFeature` или
  `GetTypeInfo()` на объекте из `GetActiveObject` падают с
  `DISP_E_MEMBERNOTFOUND` / ошибкой `EnsureModule`.
- **Причина:** на некоторых сборках SolidWorks dispatch из `GetActiveObject`
  не отдаёт type info, и позднее связывание не может разрешить имена методов.
- **Обход:** раннее связывание — сгенерировать makepy-обёртки из установленной
  typelib и оборачивать dispatch в нужные интерфейсные классы (так сделано в
  hjbaard/SolidWorks-MCP, `binding.py`). Сейчас `swcom.py` работает на позднем
  связывании и на SW 2023 (31.2.1) проблем не показывал; держать в уме, если
  появятся сбои после обновления SolidWorks.

## Шаблон чертежа

- Скрипт ищет шаблон `NEW SappFire 25.DRWDOT` в
  `%PROGRAMDATA%\SOLIDWORKS\...\templates`, затем в `%APPDATA%\SolidWorks`.
  Если шаблона нет — передать `--template`.

## Чертежи замедляются / теряют размеры после серии вызовов

- **Симптом:** после многих вызовов построения чертежей SolidWorks подвисает,
  чертёж строится дольше обычного и остаётся без размеров.
- **Причина (по опыту hjbaard/SolidWorks-MCP):** опция SolidWorks
  *Enhanced graphics performance*.
- **Обход:** Tools → Options → System Options → Performance → выключить
  *Enhanced graphics performance*, перезапустить SolidWorks. У hjbaard
  `make_drawing` замедлялся с 8 до 16 с и ставил 0 размеров; с выключенной
  опцией — стабильно ~7 с.

## Первый COM-вызов медленный (`gen_py`)

- pywin32 при первом обращении к SolidWorks генерирует обёртки из typelib в
  `%TEMP%\gen_py`. Если кэш испорчен (`EnsureModule`/`AttributeError`) —
  удалить `gen_py` и повторить.
