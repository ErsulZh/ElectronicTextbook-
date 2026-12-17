FROM node:22-bookworm-slim
RUN apt-get update && apt-get install -y --no-install-recommends libreoffice-writer libreoffice-math fonts-dejavu-core fonts-liberation && rm -rf /var/lib/apt/lists/*
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci --omit=dev --ignore-scripts && npm cache clean --force
COPY server.js ./
COPY src ./src
ENV NODE_ENV=production TEXTBOOK_HOSTED=1 NODE_OPTIONS=--max-old-space-size=96
USER node
CMD ["node", "server.js"]
