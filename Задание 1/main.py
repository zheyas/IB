# Тестовое задание 1: Анализ финансовых транзакций и клиентов
# Описание: Очистка данных, анализ, объединение, визуализация и прогнозирование
# Отчет в README.md

import pandas as pd
import numpy as np
import json
from datetime import datetime, timedelta
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.linear_model import LinearRegression
import warnings

warnings.filterwarnings('ignore')


# 1. ЗАГРУЗКА ДАННЫХ


# Загрузка данных о клиентах из JSON-файла
with open('clients_data.json', 'r', encoding='utf-8') as f:
    clients_data = json.load(f)
df_clients = pd.DataFrame(clients_data)

# Загрузка данных о транзакциях из Excel-файла
# Если файл не найден, используются уже загруженные данные
try:
    df_trans = pd.read_excel('transactions_data.xlsx')
except FileNotFoundError:
    print("Файл transactions_data.xlsx не найден, используются существующие данные...")


# 2. ОЧИСТКА И ПОДГОТОВКА ДАННЫХ


print("Начальная очистка данных...")

# ----- Очистка транзакций -----
# Удаление записей без идентификатора транзакции
df_trans = df_trans.dropna(subset=['transaction_id'])


# Функция для обработки дат (корректные преобразуем, некорректные помечаем как NaT)
def parse_date(date_val):
    if pd.isna(date_val):
        return pd.NaT
    try:
        return pd.to_datetime(date_val)
    except:
        return pd.NaT


# Применяем функцию к полю с датами
df_trans['transaction_date'] = df_trans['transaction_date'].apply(parse_date)
# Удаляем строки с некорректными датами
invalid_dates = df_trans['transaction_date'].isna()
print(f"Найдено {invalid_dates.sum()} строк с некорректными датами. Удаляем.")
df_trans = df_trans[~invalid_dates]

# Удаление отрицательных сумм (выручка не может быть отрицательной)
negative_amounts = df_trans['amount'] < 0
print(f"Найдено {negative_amounts.sum()} отрицательных сумм. Удаляем.")
df_trans = df_trans[~negative_amounts]

# Замена "Неизвестная услуга" на "Прочее" для корректной группировки
df_trans['service'] = df_trans['service'].replace('Неизвестная услуга', 'Прочее')

# Удаление дубликатов строк
initial_len = len(df_trans)
df_trans = df_trans.drop_duplicates()
print(f"Удалено {initial_len - len(df_trans)} дубликатов.")

# Замена "Неизвестно" на "Другое" в способах оплаты
df_trans['payment_method'] = df_trans['payment_method'].replace('Неизвестно', 'Другое')

# ----- Очистка клиентов -----
# Удаление клиентов без идентификатора
df_clients = df_clients.dropna(subset=['id'])
# Удаление клиентов с пропущенным возрастом или капиталом (ключевые поля для анализа)
df_clients_clean = df_clients.dropna(subset=['age', 'net_worth']).copy()
print(f"Клиентов после удаления пропусков в age и net_worth: {len(df_clients_clean)}")
# Заполнение пропусков в поле gender
df_clients_clean['gender'] = df_clients_clean['gender'].fillna('Не указан')


# 3. АНАЛИЗ ДАННЫХ


print("\n" + "=" * 50)
print("АНАЛИЗ ДАННЫХ")
print("=" * 50)

# 3.1 Топ-5 наиболее популярных услуг по количеству заказов
top_services = df_trans['service'].value_counts().head(5)
print("\nТоп-5 услуг по количеству заказов:")
print(top_services)

# 3.2 Средняя сумма транзакций по каждому городу
avg_amount_city = df_trans.groupby('city')['amount'].mean().sort_values(ascending=False)
print("\nСредняя сумма транзакций по городам (топ-5):")
print(avg_amount_city.head())

# 3.3 Услуга с наибольшей выручкой (по сумме amount)
revenue_by_service = df_trans.groupby('service')['amount'].sum().sort_values(ascending=False)
top_service_revenue = revenue_by_service.head(1)
print("\nУслуга с наибольшей выручкой:")
print(top_service_revenue)

# 3.4 Процент транзакций по способам оплаты
payment_pct = df_trans['payment_method'].value_counts(normalize=True) * 100
print("\nПроцент транзакций по способам оплаты:")
print(payment_pct)

# 3.5 Выручка за последний месяц
last_date = df_trans['transaction_date'].max()
first_day_last_month = last_date.replace(day=1)
revenue_last_month = df_trans[df_trans['transaction_date'] >= first_day_last_month]['amount'].sum()
print(
    f"\nВыручка за последний месяц (с {first_day_last_month.date()} по {last_date.date()}): {revenue_last_month:,.2f}")


# 4. ОБЪЕДИНЕНИЕ ДАННЫХ И АНАЛИЗ ПО УРОВНЯМ АКТИВОВ


print("\n" + "=" * 50)
print("АНАЛИЗ ПО УРОВНЯМ АКТИВОВ")
print("=" * 50)

# Объединение транзакций с данными клиентов (left join для сохранения всех транзакций)
df_merged = pd.merge(df_trans, df_clients_clean, left_on='client_id', right_on='id', how='left')


# Функция для определения уровня капитала клиента
def capital_level(worth):
    if pd.isna(worth):
        return 'Неизвестно'
    elif worth < 100000:
        return 'Низкий капитал'
    elif worth <= 1000000:
        return 'Средний капитал'
    else:
        return 'Высокий капитал'


# Создание новой колонки с уровнем активов
df_merged['capital_level'] = df_merged['net_worth'].apply(capital_level)

# Анализ выручки по категориям клиентов
revenue_by_capital = df_merged.groupby('capital_level')['amount'].sum().sort_values(ascending=False)
print("\nВыручка по категориям клиентов:")
print(revenue_by_capital)

# Определение категории с наибольшей выручкой
if len(revenue_by_capital) > 0:
    print("\nКатегория с наибольшей выручкой:", revenue_by_capital.index[0])

# Количество транзакций по уровням капитала
count_by_capital = df_merged['capital_level'].value_counts()
print("\nКоличество транзакций по уровням:")
print(count_by_capital)


# 5. ВИЗУАЛИЗАЦИЯ ДАННЫХ


print("\n" + "=" * 50)
print("ВИЗУАЛИЗАЦИЯ")
print("=" * 50)

# Настройка стиля графиков
sns.set_style('whitegrid')
plt.rcParams['font.size'] = 10
plt.rcParams['figure.figsize'] = (16, 12)

fig = plt.figure()

# 5.1 Распределение сумм транзакций
ax1 = plt.subplot(2, 2, 1)
sns.histplot(df_trans['amount'], bins=50, kde=True, color='skyblue')
plt.title('Распределение сумм транзакций', fontsize=12, fontweight='bold')
plt.xlabel('Сумма транзакции')
plt.ylabel('Частота')

# 5.2 Диаграмма выручки по услугам
ax2 = plt.subplot(2, 2, 2)
bars = plt.bar(range(len(revenue_by_service)), revenue_by_service.values, color='coral')
plt.title('Выручка по видам услуг', fontsize=12, fontweight='bold')
plt.ylabel('Сумма выручки')
plt.xticks(range(len(revenue_by_service)), revenue_by_service.index, rotation=45, ha='right')
# Добавление подписей значений над столбцами
for i, (bar, v) in enumerate(zip(bars, revenue_by_service.values)):
    plt.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.02 * max(revenue_by_service.values),
             f'{v / 1e6:.1f}M', ha='center', va='bottom', fontsize=8, rotation=0)

# 5.3 Зависимость средней суммы транзакции от возраста
ax3 = plt.subplot(2, 2, 3)
if len(df_merged.dropna(subset=['age'])) > 0:
    # Группировка по возрасту и расчет средней суммы
    age_amount = df_merged.dropna(subset=['age']).groupby('age')['amount'].mean().reset_index()
    # Построение scatter plot с линией тренда
    sns.regplot(data=age_amount, x='age', y='amount', scatter_kws={'alpha': 0.5, 's': 30},
                line_kws={'color': 'red', 'linewidth': 2})
    plt.title('Средняя сумма транзакции по возрасту', fontsize=12, fontweight='bold')
    plt.xlabel('Возраст клиента')
    plt.ylabel('Средняя сумма транзакции')
else:
    plt.text(0.5, 0.5, 'Недостаточно данных', ha='center', fontsize=12, transform=ax3.transAxes)

# 5.4 Круговая диаграмма способов оплаты
ax4 = plt.subplot(2, 2, 4)
# Генерация цветовой палитры
colors = plt.cm.Set3(np.linspace(0, 1, len(payment_pct)))
# Построение круговой диаграммы
wedges, texts, autotexts = plt.pie(payment_pct.values,
                                   labels=None,
                                   autopct='%1.1f%%',
                                   colors=colors,
                                   startangle=90,
                                   textprops={'fontsize': 9, 'fontweight': 'bold'},
                                   pctdistance=0.85)
# Добавление легенды справа от диаграммы
plt.legend(wedges, payment_pct.index,
           title="Способ оплаты",
           loc="center left",
           bbox_to_anchor=(1, 0, 0.5, 1),
           fontsize=10,
           title_fontsize=11)
plt.title('Распределение способов оплаты', fontsize=12, fontweight='bold', pad=20)
plt.axis('equal')  # Обеспечивает круглую форму

plt.tight_layout()
plt.subplots_adjust(right=0.85)  # Отступ для легенды
plt.show()
print("Графики отображены.")


# 6. ПРОГНОЗИРОВАНИЕ СПРОСА НА СЛЕДУЮЩИЙ МЕСЯЦ


print("\n" + "=" * 50)
print("ПРОГНОЗИРОВАНИЕ")
print("=" * 50)

# Подготовка данных: количество транзакций по дням
df_trans['date'] = df_trans['transaction_date'].dt.date
daily_counts = df_trans.groupby('date').size().reset_index(name='count')
daily_counts['date'] = pd.to_datetime(daily_counts['date'])
daily_counts = daily_counts.sort_values('date')

# Проверка наличия достаточного количества данных для прогноза
if len(daily_counts) > 5:
    # Создание числового признака - порядковый номер дня
    daily_counts['day_num'] = (daily_counts['date'] - daily_counts['date'].min()).dt.days

    # Подготовка данных для модели
    X = daily_counts[['day_num']]
    y = daily_counts['count']

    # Обучение модели линейной регрессии
    model = LinearRegression()
    model.fit(X, y)

    # Прогноз на следующие 30 дней
    last_day_num = daily_counts['day_num'].max()
    future_days = np.arange(last_day_num + 1, last_day_num + 31).reshape(-1, 1)
    pred_counts = model.predict(future_days)
    pred_counts = np.maximum(pred_counts, 0)  # Исключение отрицательных значений

    # Суммарный прогноз на месяц
    forecast_total = pred_counts.sum()
    print(f"\nПрогнозируемое общее количество транзакций в следующем месяце: {forecast_total:.0f}")

    # Визуализация прогноза
    plt.figure(figsize=(12, 6))
    plt.plot(daily_counts['date'], daily_counts['count'], 'b-', label='Фактические данные', linewidth=2)

    future_dates = pd.date_range(start=daily_counts['date'].max() + timedelta(days=1), periods=30, freq='D')
    plt.plot(future_dates, pred_counts, 'r--', label='Прогноз (линейная регрессия)', linewidth=2)

    plt.title('Прогноз количества транзакций на следующий месяц', fontsize=14, fontweight='bold')
    plt.xlabel('Дата')
    plt.ylabel('Количество транзакций')
    plt.legend()
    plt.grid(True, alpha=0.3)
    plt.tight_layout()
    plt.show()
else:
    print("\nНедостаточно данных для построения прогноза.")

# 7. ИТОГОВЫЕ ВЫВОДЫ


print("\n" + "=" * 50)
print("ИТОГОВЫЕ ВЫВОДЫ")
print("=" * 50)

# Форматирование чисел для вывода
revenue_last_month_formatted = f"{revenue_last_month:,.0f}".replace(",", " ")
top_service_revenue_formatted = f"{top_service_revenue.iloc[0]:,.0f}".replace(",", " ")

# Определение направления тренда
if len(daily_counts) > 5:
    trend = 'Растущий' if model.coef_[0] > 0 else 'Падающий' if model.coef_[0] < 0 else 'Стабильный'
else:
    trend = 'Не определен'

# Вывод всех результатов анализа
print(f"""
1. ОЧИСТКА ДАННЫХ:
   - Удалено {negative_amounts.sum()} строк с отрицательными суммами
   - Удалено {invalid_dates.sum()} строк с некорректными датами
   - Удалено {initial_len - len(df_trans)} дубликатов
   - Клиенты с пропущенными age/net_worth исключены из анализа

2. АНАЛИЗ:
   - Самая популярная услуга: {top_services.index[0]} ({top_services.iloc[0]} транзакций)
   - Город с наибольшей средней суммой: {avg_amount_city.index[0]} ({avg_amount_city.iloc[0]:.2f})
   - Услуга с наибольшей выручкой: {top_service_revenue.index[0]} ({top_service_revenue_formatted})
   - Основной способ оплаты: {payment_pct.index[0]} ({payment_pct.iloc[0]:.1f}%)
   - Выручка за последний месяц: {revenue_last_month_formatted}

3. АНАЛИЗ ПО УРОВНЮ АКТИВОВ:
   - Клиенты с наибольшей выручкой: {revenue_by_capital.index[0] if len(revenue_by_capital) > 0 else 'N/A'}
   - Доля выручки от клиентов с высоким капиталом: {(revenue_by_capital.iloc[0] / revenue_by_capital.sum() * 100):.1f}%

4. ПРОГНОЗ:
   - Ожидаемое количество транзакций в следующем месяце: {forecast_total:.0f}
   - Тренд: {trend}
""")
