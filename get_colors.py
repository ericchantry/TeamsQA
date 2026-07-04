import cv2
import numpy as np
from collections import Counter
from sklearn.cluster import KMeans

# Load image
img = cv2.imread('/tmp/file_attachments/tyler_Talking Ts_RGB.png')
img = cv2.cvtColor(img, cv2.COLOR_BGR2RGB)

# Reshape
pixels = img.reshape(-1, 3)

# Remove white/transparent backgrounds roughly (keeping non-white)
pixels = np.array([p for p in pixels if not (p[0] > 240 and p[1] > 240 and p[2] > 240)])

# Find 2 dominant colors
kmeans = KMeans(n_clusters=2)
kmeans.fit(pixels)
colors = kmeans.cluster_centers_

for color in colors:
    print(f"#{int(color[0]):02x}{int(color[1]):02x}{int(color[2]):02x}")
