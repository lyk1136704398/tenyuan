from sentence_transformers import SentenceTransformer
from sklearn.metrics.pairwise import cosine_similarity
import numpy as np
from backend.config.config import STANDARD_FIELDS

# 模型全局加载
model = SentenceTransformer("paraphrase-multilingual-MiniLM-L12-v2")

standard_embeddings = model.encode(STANDARD_FIELDS)


def match_fields_ai(client_columns, threshold=0.55):
    """客户列名 -> 标准字段映射。先精确匹配，再 AI 语义匹配（降低阈值提高匹配率）。"""
    mapping = {}

    # 1) 精确匹配：客户列名与标准字段完全一致
    for std in STANDARD_FIELDS:
        for col in client_columns:
            if str(col).strip() == std:
                mapping[std] = col
                break

    # 2) AI 匹配：未匹配到的标准字段用语义相似度
    client_embeddings = model.encode(client_columns)
    for i, col in enumerate(client_columns):
        std_matched = None
        for k in mapping:
            if mapping[k] == col:
                std_matched = k
                break
        if std_matched:
            continue
        similarities = cosine_similarity([client_embeddings[i]], standard_embeddings)[0]
        best_idx = int(np.argmax(similarities))
        best_score = similarities[best_idx]
        std = STANDARD_FIELDS[best_idx]
        if best_score >= threshold and std not in mapping:
            mapping[std] = col

    return mapping
