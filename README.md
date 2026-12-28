# solidworks-fabrication

Qoder-скилл для SolidWorks: чертежи A4 для гибки (развёртка + согнутый вид),
сборочный чертёж с разнесённым видом и DXF для лазерной резки из папки заказа.

GitHub: https://github.com/rekkonltd/solidworks-fabrication (публичный)

Здесь — **репозиторий-источник**. Боевая копия, которую видит Qoder,
лежит в `C:\Users\user\.qoder\skills\solidworks-fabrication\` и обновляется
только через `deploy.cmd`.

## Структура

```
SKILL.md       описание скилла для агента (что делает, запуск, что проверять)
run.cmd        запуск swfab.py; run.cmd --selftest — смоук-тест
scripts/       swcom.py, swmodel.py, swfab.py, swdrawing.py, swdxf.py, selftest.py
tests/         эталоны и тестовые материалы (probe_bend.pdf), план проверок
docs/          заметки по API и отладке (NOTES.md)
deploy.cmd     выкладка репо -> ~\.qoder\skills\solidworks-fabrication
sync.cmd       синхронизация с GitHub (pull --rebase + push)
```

## Рабочий цикл

1. Правим **только здесь**, не в `~\.qoder\skills\...`.
2. Проверяем: `run.cmd --selftest --offline` (быстрый, без SolidWorks),
   затем `run.cmd --selftest "путь\к\копии\пробного\заказа"` при запущенном
   SolidWorks — полный E2E-выпуск на временной копии (рабочие CAD-файлы
   не трогаем).
3. `deploy.cmd` — зеркалит репо в боевую папку (`tests/`, `docs/`, `.git`
   и `__pycache__` не копируются, лишнее в боевой папке удаляется).
4. Коммит и пуш:

```bat
git add -A
git commit -m "что изменено"
git push
```

Проще: `sync.cmd` — `git pull --rebase --autostash` и `git push`.
Для синхронизации с другой машины: `git pull --ff-only` (или `sync.cmd`),
затем `deploy.cmd`.

## Откат

Рабочие версии помечаются тегами (`v0.1-working`, ...).

```bat
git checkout v0.1-working
deploy.cmd
```

(для продолжения разработки вернуться на `main`: `git checkout main`).

## Ветки для экспериментов

```bat
git switch -c experiments/имя-эксперимента
...
deploy.cmd        rem проверили на SolidWorks — можно сливать
git switch main
git merge experiments/имя-эксперимента
```

## Платформа

- Windows, SolidWorks 2023 (проверено на 31.2.1), Python 3.12 + `pywin32` + `ezdxf`.
- Тяжёлые COM-проверки выполняются только локально, где установлен SolidWorks.
