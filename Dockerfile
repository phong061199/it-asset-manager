# Multi-stage Docker build for EMASI Nam Long Asset Manager
FROM node:22-alpine AS builder

WORKDIR /app

COPY package*.json ./
RUN npm install

COPY . .
RUN npm run build

# Stage 2: Runtime image
FROM node:22-alpine

WORKDIR /app

COPY backend/package*.json ./backend/
RUN cd backend && npm install --omit=dev

COPY backend ./backend
COPY --from=builder /app/dist ./dist

ENV PORT=3446
ENV NODE_ENV=production

EXPOSE 3446

CMD ["node", "backend/server.js"]
