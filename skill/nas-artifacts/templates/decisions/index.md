# 待決定：功能 X 的設計

> [!IMPORTANT]
> 動工前有 **2 個**決定要你選。每項都附了我的建議與根據，選完（可加備註）回來說一聲，我會讀你的選擇照著做。

<p id="decision-summary">載入中…</p>

## 1. 資料存在哪裡

**要決定的事**：設定要存在本機檔案還是伺服器資料庫。影響換電腦時設定會不會跟著走。

```mermaid
flowchart LR
  A[使用者改設定] --> B{存哪裡}
  B -- 本機 --> C[只有這台看得到]
  B -- 伺服器 --> D[每台都同步]
```

| 選項 | 好處 | 代價 |
|---|---|---|
| 本機檔案 | 離線可用、不用改後端 | 換電腦要重設 |
| 伺服器 | 每台同步 | 多一支 API、要處理衝突 |

> [!TIP]
> **建議：伺服器。** 你平常在三台機器之間切換（根據：過去兩週的 session 分布在 Mac mini、MacBook Pro、ubuntu）。

<div class="decision" data-id="storage" data-options="本機檔案|伺服器" data-recommend="伺服器"></div>

## 2. 舊資料怎麼處理

**要決定的事**：上線時，已經存在的舊設定要自動搬過去，還是讓使用者重設。

範例：搬遷後的設定長這樣。

```json
{ "theme": "dark", "migratedFrom": "v1" }
```

> [!TIP]
> **建議：自動搬。** 舊格式只有 3 個欄位，搬遷程式約 20 行，有單元測試覆蓋。

<div class="decision" data-id="migration" data-options="自動搬|讓使用者重設" data-recommend="自動搬"></div>

<script src="decide.js"></script>
