# syntax=docker/dockerfile:1
#
# Corporate self-host image: Node HTTP + WebSocket (server/index.js).
# File-backed persistence under /app/data. Not used by Grok Build hosting.

FROM node:22-bookworm-slim AS deps
WORKDIR /app
RUN --mount=type=cache,target=/root/.npm \
    --mount=type=bind,source=package.json,target=package.json \
    --mount=type=bind,source=package-lock.json,target=package-lock.json \
    --mount=type=secret,id=npmrc,target=/root/.npmrc,required=false \
    npm ci --omit=dev

# Local iteration with bind mounts (see compose.yaml target: dev)
FROM deps AS dev
WORKDIR /app
ENV NODE_ENV=development \
    PEER_REVIEW_SELF_HOST=1 \
    PORT=3847 \
    HOST=0.0.0.0
COPY --link package.json package-lock.json ./
COPY --link server ./server
COPY --link public ./public
COPY --link sample ./sample
COPY --link cursor ./cursor
RUN mkdir -p /app/data
EXPOSE 3847
CMD ["node", "server/index.js"]

FROM node:22-bookworm-slim AS production
WORKDIR /app
ENV NODE_ENV=production \
    PEER_REVIEW_SELF_HOST=1 \
    PORT=3847 \
    HOST=0.0.0.0

RUN groupadd --system --gid 1001 appgroup \
  && useradd --system --uid 1001 --gid appgroup \
       --home-dir /app --shell /usr/sbin/nologin appuser

COPY --from=deps --link /app/node_modules ./node_modules
COPY --link package.json package-lock.json ./
COPY --link server ./server
COPY --link public ./public
COPY --link sample ./sample
COPY --link cursor ./cursor

RUN mkdir -p /app/data \
  && chown -R appuser:appgroup /app

USER appuser
EXPOSE 3847
VOLUME ["/app/data"]
CMD ["node", "server/index.js"]
