FROM node:22-alpine

WORKDIR /app
COPY package.json ./
RUN npm install --omit=dev --no-audit --no-fund
COPY src ./src
COPY skills ./skills
COPY LICENSE README.md ./

ENTRYPOINT ["node", "src/server.mjs"]
