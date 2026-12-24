# node:24-alpine 因為 store.js 用內建的 node:sqlite（Node 22.13 起不必加旗標），維持零 npm 依賴。
#
# ⚠️ COPY 路徑相對 repo 根：railway up 的建置脈絡是 git root（不是本資料夾），
# 由 service 變數 RAILWAY_DOCKERFILE_PATH 指到本檔案。根目錄的 .dockerignore
# 必須留有 `!projects/event-linkbook` 例外，否則 COPY 會找不到檔案。
FROM node:24-alpine
WORKDIR /app
COPY projects/event-linkbook/index.html /app/index.html
COPY projects/event-linkbook/server.js  /app/server.js
COPY projects/event-linkbook/auth.js    /app/auth.js
COPY projects/event-linkbook/store.js   /app/store.js
COPY projects/event-linkbook/images.js  /app/images.js
COPY projects/event-linkbook/weather.js /app/weather.js
COPY projects/event-linkbook/chips.js   /app/chips.js
COPY projects/event-linkbook/chips-seed.json /app/chips-seed.json
COPY projects/event-linkbook/macro.js   /app/macro.js
COPY projects/event-linkbook/macro-seed.json /app/macro-seed.json
EXPOSE 8080
CMD ["node", "/app/server.js"]
