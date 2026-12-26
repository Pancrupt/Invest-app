# Бот второго бассейна, online

[![Deploy to Render](https://render.com/images/deploy-to-render-button.svg)](https://render.com/deploy?repo=https://github.com/Pancrupt/Invest-app/tree/basen2-online)

Работает на Render (бесплатный план), данные в Supabase, проект `basen2-bot`. С ботом Хелма (ветка `pool-bot-updates`) не связан, ветки не сливать.

- Настройки: переменные окружения сервиса на Render, список в `render.yaml`. Токен только там, в репозиторий не класть.
- Новая версия: поднять `VERSION`, закоммитить в эту ветку, Render пересоберёт бота. Кнопка «Aktualizuj» в боте online не используется.
- Без сообщений 15 минут сервер засыпает, следующее сообщение будит его примерно за минуту. Пока он спит, действия по расписанию откладываются.
- Перенос на компьютер или VPS: `/archiwum` пришлёт `state.json`.
