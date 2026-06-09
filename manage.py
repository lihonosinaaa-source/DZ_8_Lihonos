'''from sklearn.datasets import make_blobs
import pandas as pd
dataset, classes = make_blobs(n_samples=200, n_features=2, centers=4, cluster_std=0.5, random_state=0)
df = pd.DataFrame(dataset, columns=['var1', 'var2'])
print(df.head(2))

import matplotlib.pyplot as plt

fig, ax = plt.subplots()
ax.plot([1,2,3,4], [1,4,2,5])
plt.ylabel('some numbers')
plt.savefig('chart.png')

from yellowbrick.cluster import KElbowVisualizer
from sklearn.cluster import KMeans
model = KMeans()
visualizer = KElbowVisualizer(model, k=(1,12)).fit(df)
visualizer.show(outpath="elow_plot.png")

kmens =  KMeans(n_clusters=4, init='k-means++', random_state=0).fit(df)
print(kmens.labels_)
print(kmens.cluster_centers_)
print(kmens.inertia_)
print(kmens.n_iter_)

from collections import  Counter
Counter(kmens.labels_)
print(Counter(kmens.labels_))

import seaborn as sns
import matplotlib.pyplot as plt
sns.scatterplot(data=df, x='var1', y='var2', hue=kmens.labels_)
plt.savefig('img.png')

plt.scatter(kmens.cluster_centers_[:,0], kmens.cluster_centers_[:,1], marker="X", s=80, c='r', label='centroids')
plt.legend()
plt.savefig('img.png')'''

Блок 1: Импорт библиотек и генерация данных
import numpy as np
import pandas as pd
from sklearn.cluster import KMeans
from sklearn.preprocessing import LabelEncoder
from collections import Counter
import matplotlib.pyplot as plt
from mpl_toolkits.mplot3d import Axes3D
from yellowbrick.cluster import KElbowVisualizer
import matplotlib.font_manager as fm

#Генерация данных
np.random.seed(42)
n_samples = 200
param1 = np.random.uniform(0, 1, n_samples)
param2 = np.random.uniform(-2, 2, n_samples)
param3_text = np.random.choice(["да", "нет"], n_samples)
le = LabelEncoder()
param3_encoded = le.fit_transform(param3_text)  # "да" → 1, "нет" → 0

# Создаём DataFrame с исходными данными
df_raw = pd.DataFrame({
    'param1': param1,
    'param2': param2,
    'param3_text': param3_text,
    'param3_encoded': param3_encoded
})

# Данные для кластеризации
data_for_clustering = df_raw[['param1', 'param2', 'param3_encoded']].values

#Блок 2: Определение оптимального числа кластеров
model = KMeans(random_state=42)

visualizer = KElbowVisualizer(
    model, 
    k=(2,10), 
    metric='distortion', 
    timings=True,
    locate_legend='best'
)

visualizer.fit(data_for_clustering)

# Настраиваем легенду
ax = plt.gca()
ax.legend(loc='upper right')

visualizer.show(outpath="elbow_method.png")

# Получаем оптимальное количество кластеров
optimal_k = visualizer.elbow_value_
print(f"\nОптимальное число кластеров (по методу локтя): {optimal_k}")

#Блок 3: Обучение модели K-Means
kmeans = KMeans(n_clusters=optimal_k, init='k-means++', random_state=42, n_init=10)
kmeans.fit(data_for_clustering)

# Получаем результаты
labels = kmeans.labels_
centroids = kmeans.cluster_centers_
inertia = kmeans.inertia_
iterations = kmeans.n_iter_

#Блок 4: Вывод результатов
df_raw['cluster'] = labels

print("\n1. Прогнозируемые кластеры для каждой точки (первые 20):")
print(df_raw[['param1', 'param2', 'param3_text', 'cluster']].head(20))

print("\n2. Координаты центроидов для каждого кластера:")
for i, centroid in enumerate(centroids):
    print(f"   Кластер {i}: [{centroid[0]:.4f}, {centroid[1]:.4f}, {centroid[2]:.4f}]")

print(f"\n3. Внутрикластерная сумма квадратов (Inertia): {inertia:.4f}")

print(f"\n4. Количество итераций для получения минимальной суммы квадратов: {iterations}")

print("\n5. Размер каждого кластера:")
cluster_sizes = Counter(labels)
for cluster_id, size in sorted(cluster_sizes.items()):
    print(f"   Кластер {cluster_id}: {size} точек")

print("\n6. Статистика по кластерам (средние значения параметров):")
cluster_stats = df_raw.groupby('cluster')[['param1', 'param2', 'param3_encoded']].mean()
print(cluster_stats)

#Блок 5: Визуализация результатов
fig = plt.figure(figsize=(12, 9))
ax = fig.add_subplot(111, projection='3d')
colors = ['red', 'blue', 'green', 'orange', 'purple', 'brown', 'pink', 'gray']

# Рисуем точки каждого кластера
for cluster_id in range(optimal_k):
    cluster_data = df_raw[df_raw['cluster'] == cluster_id]
    ax.scatter(cluster_data['param1'], 
               cluster_data['param2'], 
               cluster_data['param3_encoded'],
               c=colors[cluster_id % len(colors)], 
               label=f'Кластер {cluster_id}',
               s=50, alpha=0.7, edgecolors='black', linewidth=0.5)

# Рисуем центроиды
ax.scatter(centroids[:, 0], 
           centroids[:, 1], 
           centroids[:, 2],
           c='black', 
           marker='X', 
           s=300, 
           edgecolors='white',
           linewidths=2,
           label='Центроиды')

# Настройка подписей осей
ax.set_xlabel('Параметр 1 (диапазон [0, 1])', fontsize=12, labelpad=10)
ax.set_ylabel('Параметр 2 (диапазон [-2, 2])', fontsize=12, labelpad=10)
ax.set_zlabel('Параметр 3 (0 = нет, 1 = да)', fontsize=12, labelpad=10)

# Настройка делений оси Z
ax.set_zticks([0, 1])
ax.set_zticklabels(['нет', 'да'])

# Заголовок и легенда
ax.set_title('3D Визуализация кластеризации данных (метод K-Means)', fontsize=14, pad=20)
ax.legend(title='Кластеры', loc='upper right', fontsize=10)

# Добавляем сетку
ax.grid(True, alpha=0.3)

# Сохраняем 3D график
plt.savefig('clustering_3d_visualization.png', dpi=150, bbox_inches='tight')
plt.show()
