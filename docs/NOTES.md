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
