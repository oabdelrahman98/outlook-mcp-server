FROM node:22.12-alpine AS builder

WORKDIR /app

# Copy package files
COPY package*.json ./
COPY tsconfig.json ./
COPY src/ ./src/

# Install dependencies and build
RUN npm install
RUN npm run build

# Production stage
FROM node:22-alpine AS release

WORKDIR /app

# Copy built files
COPY --from=builder /app/dist ./dist
COPY --from=builder /app/package.json ./
COPY --from=builder /app/package-lock.json ./

# Set environment
ENV NODE_ENV=production
ENV PORT=80

# Install production dependencies only
RUN npm ci --ignore-scripts --omit-dev

# Start the server
CMD ["node", "dist/index.js"]
