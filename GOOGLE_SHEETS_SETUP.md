# Google Sheets / Apps Script 串接設定

此專案以 Google Apps Script Web App 作為 Streamlit 與試算表之間的 API。後端程式在 [`apps_script/Code.gs`](apps_script/Code.gs)，綁定的試算表 ID 已填入程式，並預期存在 `Transactions` 和 `Budget` 兩個分頁。

> Apps Script API 建立權限未包含在目前可用的 Google Workspace 連線範圍內，因此需由試算表擁有者在 Google Apps Script 介面完成首次建立及部署。本文不包含、也不應在 GitHub 提交任何 token。

## 1. 建立 Apps Script

1. 用有權編輯該試算表的 Google 帳戶開啟 [My_Finance_DB](https://docs.google.com/spreadsheets/d/10hzyBEUpXIo3E8yQf-jmYiotIxU3f1kvVYVOFiu15xI/edit)。
2. 在試算表選 **擴充功能 → Apps Script**，建立綁定此試算表的專案。
3. 將編輯器預設的 `Code.gs` 全部替換為 repo 中 [`apps_script/Code.gs`](apps_script/Code.gs) 的內容並儲存。
4. 在 Apps Script 左側 **專案設定** → **指令碼屬性** 新增：
   - 屬性：`API_TOKEN`
   - 值：自行產生的長隨機密碼（建議至少 32 個隨機位元組）。

不要把 token 放入試算表、Apps Script 原始碼、GitHub repo 或公開訊息中。

## 2. 部署 Web App

1. Apps Script 右上角選 **部署 → 新增部署**。
2. 類型選 **網頁應用程式**。
3. **執行身分**選「我」；**誰可以存取**選「所有人」。
4. 按部署，依 Google 提示授權指令碼存取試算表。
5. 複製 Web App 網址，格式類似 `https://script.google.com/macros/s/.../exec`。

Web App 對外可呼叫，但每個請求都必須附帶 URL query 的 `token`，否則會被拒絕。任何取得含 token 完整網址的人，仍可能讀寫試算表；請把它視為密碼。

## 3. 設定 Streamlit Secret

在 Streamlit app 的部署平台設定以下兩個 Secret：

```toml
GAS_URL = "https://script.google.com/macros/s/你的部署ID/exec"
API_TOKEN = "與 Apps Script 指令碼屬性相同的長隨機密碼"
```

此 app 透過 `st.secrets["GAS_URL"]` 取得端點，並以 `st.secrets["API_TOKEN"]` 作為請求驗證 token，隨請求送出。不要把 token 或完整請求網址寫入 GitHub、公開 issue 或程式碼。更新 Secret 後重新啟動或重新部署 app。

## API 動作

- `GET`：回傳 `transactions`、`budget` 陣列，並為交易列加上 `SheetRow`。
- `POST` JSON `{"action":"append","rows":[...]}`：新增交易列，列順序為 `Date, Type, Category, Tag, Payment, Amount, Note`。
- `POST` JSON `{"action":"delete","row_index":2}`：刪除交易工作表的指定資料列；第 1 列表頭不允許刪除。

如果 token 外洩，請立即在 Apps Script 指令碼屬性更換 `API_TOKEN`，並更新 Streamlit Secret；必要時停用舊部署。
