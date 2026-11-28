# DAX-меры

Все меры вынесены в таблицу `Меры WB`. Факты: `public Заказы`, `public Sales`, `public SalesReport` (отчёт о продажах по реализации). Справочники: `Артикулы`, `Склады`, `Регионы`, `Календарь`. Описание каждой метрики (что показывает, источник, способ расчёта) — в [Справочник_мер.xlsx](Справочник_мер.xlsx).

## Содержание

- [Заказы](#заказы)
- [Продажи, возвраты, выручка](#продажи-возвраты-выручка)
- [Расходы и маржа](#расходы-и-маржа)
- [Показатели-проценты](#показатели-проценты)
- [География продаж](#география-продаж)
- [Сравнение с предыдущим периодом](#сравнение-с-предыдущим-периодом)
- [Стрелки и цвета для карточек](#стрелки-и-цвета-для-карточек)
- [Календарь](#календарь)

---

## Заказы

### Сумма заказов WB
`discountPercent` хранится в целых процентах (0–100), поэтому делится на 100.
```dax
Сумма заказов WB =
SUMX ( 'public Заказы', 'public Заказы'[totalPrice] * ( 1 - 'public Заказы'[discountPercent] / 100 ) )
```

### Количество заказов
```dax
Количество заказов = COUNTROWS ( 'public Заказы' )
```

### Количество отмен
```dax
Количество отмен = CALCULATE ( COUNTROWS ( 'public Заказы' ), 'public Заказы'[isCancel] = TRUE () )
```

---

## Продажи, возвраты, выручка

Строки отчёта о реализации различаются по полю `supplier_oper_name`: продажи и возвраты считаются с учётом корректировок и сторно.

### Сумма продаж
```dax
Сумма продаж =
CALCULATE (
    SUM ( 'public SalesReport'[retail_price_withdisc_rub] ),
    'public SalesReport'[supplier_oper_name] IN { "Продажа", "Корректная продажа" }
)
    - CALCULATE (
        SUM ( 'public SalesReport'[retail_price_withdisc_rub] ),
        'public SalesReport'[supplier_oper_name] = "Сторно продаж"
    )
```

### Количество продаж
```dax
Количество продаж =
CALCULATE ( COUNTROWS ( 'public SalesReport' ), 'public SalesReport'[supplier_oper_name] IN { "Продажа", "Корректная продажа" } )
    - CALCULATE ( COUNTROWS ( 'public SalesReport' ), 'public SalesReport'[supplier_oper_name] = "Сторно продаж" )
```

### Сумма возвратов
```dax
Сумма возвратов =
CALCULATE (
    SUM ( 'public SalesReport'[retail_price_withdisc_rub] ),
    'public SalesReport'[supplier_oper_name] IN { "Возврат", "Корректный возврат" }
)
    - CALCULATE (
        SUM ( 'public SalesReport'[retail_price_withdisc_rub] ),
        'public SalesReport'[supplier_oper_name] = "Сторно возвратов"
    )
```

### Количество возвратов
```dax
Количество возвратов =
CALCULATE ( COUNTROWS ( 'public SalesReport' ), 'public SalesReport'[supplier_oper_name] IN { "Возврат", "Корректный возврат" } )
    - CALCULATE ( COUNTROWS ( 'public SalesReport' ), 'public SalesReport'[supplier_oper_name] = "Сторно возвратов" )
```

### Выручка, сумма выкупов, количество выкупов
Выручка — продажи за вычетом возвратов. Сумма выкупов равна выручке; количество выкупов — продажи минус возвраты в штуках.
```dax
Выручка = [Сумма продаж] - [Сумма возвратов]
Сумма выкупов = [Выручка]
Количество выкупов = [Количество продаж] - [Количество возвратов]
```

### К перечислению
Сумма к выплате продавцу: продажи и сторно возвратов минус возвраты и сторно продаж.
```dax
К перечислению =
CALCULATE (
    SUM ( 'public SalesReport'[ppvz_for_pay] ),
    'public SalesReport'[supplier_oper_name] IN { "Продажа", "Корректная продажа", "Сторно возвратов" }
)
    - CALCULATE (
        SUM ( 'public SalesReport'[ppvz_for_pay] ),
        'public SalesReport'[supplier_oper_name] IN { "Возврат", "Корректный возврат", "Сторно продаж" }
    )
```

### Количество отказов
Строки с признаком отказа (`return_amount = 1`) и ненулевой логистикой.
```dax
Количество отказов =
CALCULATE ( COUNTROWS ( 'public SalesReport' ), 'public SalesReport'[return_amount] = 1, 'public SalesReport'[delivery_rub] <> 0 )
```

---

## Расходы и маржа

### Логистика
Логистика минус сторно логистики.
```dax
Логистика =
CALCULATE ( SUM ( 'public SalesReport'[delivery_rub] ), 'public SalesReport'[supplier_oper_name] = "Логистика" )
    - CALCULATE ( SUM ( 'public SalesReport'[delivery_rub] ), 'public SalesReport'[supplier_oper_name] = "Логистика сторно" )
```

### Комиссия
Построчная комиссия считается вспомогательной мерой `_Комиссия по строкам`: `retail_price_withdisc_rub × commission_percent` минус НДС (0,2 от разницы `ppvz_sales_commission` и `ppvz_vw`). Затем по продажам она прибавляется, по возвратам вычитается.
```dax
_Комиссия по строкам =
SUMX (
    'public SalesReport',
    'public SalesReport'[retail_price_withdisc_rub] * 'public SalesReport'[commission_percent]
        - ( 'public SalesReport'[ppvz_sales_commission] - 'public SalesReport'[ppvz_vw] ) * 0.2
)

Комиссия =
CALCULATE ( [_Комиссия по строкам], 'public SalesReport'[supplier_oper_name] IN { "Продажа", "Корректная продажа", "Сторно возвратов" } )
    - CALCULATE ( [_Комиссия по строкам], 'public SalesReport'[supplier_oper_name] IN { "Возврат", "Корректный возврат", "Сторно продаж" } )
```

### Штрафы, доплаты
```dax
Штрафы = SUM ( 'public SalesReport'[penalty] )
Доплаты = SUM ( 'public SalesReport'[additional_payment] )
```

### Оплата брака
Оплата и компенсация брака: по продажам минус по возвратам.
```dax
Оплата брака =
CALCULATE (
    SUM ( 'public SalesReport'[ppvz_for_pay] ),
    'public SalesReport'[supplier_oper_name] IN { "Оплата брака", "Частичная компенсация брака" },
    'public SalesReport'[doc_type_name] = "Продажа"
)
    - CALCULATE (
        SUM ( 'public SalesReport'[ppvz_for_pay] ),
        'public SalesReport'[supplier_oper_name] IN { "Оплата брака", "Частичная компенсация брака" },
        'public SalesReport'[doc_type_name] = "Возврат"
    )
```

### Переменные расходы и маржа
```dax
Переменные расходы = [Комиссия] + [Логистика] + [Штрафы] + [Доплаты] - [Оплата брака]
Маржа = [Выручка] - [Переменные расходы]
```

---

## Показатели-проценты

`DIVIDE` защищает от деления на ноль.

```dax
Процент отмен = DIVIDE ( [Количество отмен], [Количество заказов] )
Процент продаж = DIVIDE ( [Сумма продаж], [Сумма заказов WB] )
Процент возвратов = DIVIDE ( [Сумма возвратов], [Сумма продаж] )
Процент выкупа = DIVIDE ( [Количество выкупов], [Количество заказов] )
Процент маржинальности = DIVIDE ( [Маржа], [К перечислению] - [Комиссия] )
Маржинальность к выручке = DIVIDE ( [Маржа], [Выручка] )
Процент логистики = DIVIDE ( [Логистика], [К перечислению] )
```

---

## География продаж

Сумма и количество продаж берутся из таблицы `public Sales`. Доля считается внутри выбранного контекста (`ALLSELECTED`), поэтому в сумме по таблице получается 100%.
```dax
Количество продаж (Sales) = COUNTROWS ( 'public Sales' )
Сумма продаж (Sales) = SUM ( 'public Sales'[priceWithDisc] )

Доля по регионам =
DIVIDE ( [Сумма продаж (Sales)], CALCULATE ( [Сумма продаж (Sales)], ALLSELECTED ( 'Регионы'[Регион] ) ) )

Доля по складам =
DIVIDE ( [Сумма продаж (Sales)], CALCULATE ( [Сумма продаж (Sales)], ALLSELECTED ( 'Склады'[Склад] ) ) )
```

---

## Сравнение с предыдущим периодом

Период берётся из выбранных в срезе дат. Предыдущий период имеет ту же длину и заканчивается за день до начала выбранного. Одинаковый шаблон применён к мерам: `Выручка`, `Маржа`, `Количество заказов`, `Логистика`, `Комиссия`, `Переменные расходы`, `Оплата брака`, `Процент отмен`, `Штрафы`, `Процент возвратов`, `Количество отказов`, `Процент выкупа` (мера называется `<Метрика>, пред. период`).
```dax
Выручка, пред. период =
VAR Starting = CALCULATE ( MIN ( 'Календарь'[Date] ), ALLSELECTED ( 'Календарь' ) )
VAR Ending = CALCULATE ( MAX ( 'Календарь'[Date] ), ALLSELECTED ( 'Календарь' ) )
VAR Days = DATEDIFF ( Starting, Ending, DAY ) + 1
RETURN
    CALCULATE ( [Выручка], DATESBETWEEN ( 'Календарь'[Date], Starting - Days, Starting - 1 ) )
```

Относительное изменение:
```dax
Δ Выручка, % = DIVIDE ( [Выручка] - [Выручка, пред. период], [Выручка, пред. период] )
Δ Маржа, % = DIVIDE ( [Маржа] - [Маржа, пред. период], [Маржа, пред. период] )
```

---

## Стрелки и цвета для карточек

Для каждой карточки (заказы, комиссия, логистика, переменные расходы, оплата брака, % отмен, штрафы, % возвратов, отказы, % выкупа) есть пара мер: `Стрелка <метрика>` возвращает ▲ / ▼ в зависимости от сравнения с предыдущим периодом, а `Цвет <метрика>` — цвет для условного форматирования. Пример:
```dax
Стрелка количество заказов =
VAR CurrentValue = [Количество заказов]
VAR PreviousValue = [Количество заказов, пред. период]
RETURN
    IF (
        ISBLANK ( PreviousValue ), "",
        IF ( CurrentValue > PreviousValue, "▲", IF ( CurrentValue < PreviousValue, "▼", "" ) )
    )

Цвет количество заказов =
VAR CurrentValue = [Количество заказов]
VAR PreviousValue = [Количество заказов, пред. период]
RETURN
    IF ( CurrentValue > PreviousValue, "#5FAE9A", IF ( CurrentValue < PreviousValue, "#D9566B", "#9A9A9A" ) )
```

---

## Календарь

Таблица дат строится по диапазону дат заказов. Дополнительные столбцы: год, месяц, номер и название дня недели, начало недели.
```dax
Календарь = CALENDAR ( MIN ( 'public Заказы'[Дата заказа] ), MAX ( 'public Заказы'[Дата заказа] ) )
```
