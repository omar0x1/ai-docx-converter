FROM node:20-slim

RUN apt-get update && apt-get install -y --no-install-recommends \
    pandoc \
    python3 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY package.json ./
RUN npm install --omit=dev
COPY . .

ENV PORT=7821
ENV HOST=0.0.0.0
EXPOSE 7821

CMD ["node", "server.js"]
