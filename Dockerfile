FROM node:20-alpine AS builder
WORKDIR /app
COPY package*.json ./
RUN npm ci
COPY tsconfig.json ./
COPY src ./src
RUN npm run build

FROM node:20-alpine AS runtime
WORKDIR /app
# better-sqlite3 needs a native build; copy node_modules from builder
COPY --from=builder /app/dist ./dist
COPY --from=builder /app/node_modules ./node_modules
COPY package.json ./

# Persistent volume for SQLite DB
VOLUME ["/data"]
ENV DB_PATH=/data/excel-mcp.db
ENV NODE_ENV=production

EXPOSE 3000
CMD ["node", "dist/index.js"]
