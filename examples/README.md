# Примеры

Файлы, на которых можно посмотреть инструмент без ключа WB. Все отзывы, товары и цифры здесь
выдуманы для примера.

```bash
python3 -I skills/wb-setup/wb.py reasons examples/reviews.json --max-stars 3     # причины негатива
python3 -I skills/wb-setup/wb.py preview examples/replies.json                   # пачка ответов на подтверждение
python3 -I skills/wb-setup/wb.py words examples/top.json --mine examples/mine.json --min 2
python3 -I skills/wb-setup/wb.py check-title "Термокружка автомобильная 500 мл с крышкой"
```

- `reviews.json`: отзывы в том виде, в каком их отдаёт WB API (`GET /api/v1/feedbacks`), только нужные поля.
- `replies.json`: пачка ответов, которую Claude показывает перед отправкой.
- `top.json` и `mine.json`: карточки из топа и своя карточка для `/wb-card`.
- `digest.md`: как выглядит утренняя сводка.
