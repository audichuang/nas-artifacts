FROM node:26.15.1-alpine3.24@sha256:dd6f241b9c59c6b93629e3b597f4581a834bce342b9834a68cd6cb264abe113f AS deps
WORKDIR /app
# pnpm-workspace.yaml carries the pnpm overrides recorded in the lockfile; without it --frozen-lockfile fails.
COPY package.json pnpm-lock.yaml pnpm-workspace.yaml ./
RUN npm install -g pnpm@12.31.0 && pnpm install --prod --frozen-lockfile
# Types are stripped here: running .ts keeps Node's WebAssembly TypeScript compiler in memory for good.
COPY src ./src
COPY scripts/strip-types.mjs ./
RUN node strip-types.mjs

FROM node:26.15.1-alpine3.24@sha256:dd6f241b9c59c6b93629e3b597f4581a834bce342b9834a68cd6cb264abe113f
ENV NODE_ENV=production DATA_DIR=/data APP_PORT=8790 CONTENT_PORT=8791
WORKDIR /app
COPY --from=deps /app/node_modules ./node_modules
COPY package.json ./
COPY --from=deps /app/src ./src
COPY public ./public
COPY content ./content
# The server runs plain node; the base image's bundled npm and corepack are never used at runtime,
# and npm's own dependencies (undici, brace-expansion) were every HIGH finding Trivy reported here.
# apk upgrade: the pinned base can trail Alpine's security fixes (busybox, OpenSSL); Trivy found 7 HIGH on 2026-12-16.
RUN apk upgrade --no-cache \
  && rm -rf /usr/local/lib/node_modules/npm /usr/local/lib/node_modules/corepack \
      /usr/local/bin/npm /usr/local/bin/npx /usr/local/bin/corepack \
  && mkdir -p /data && chown node:node /data
USER node
VOLUME ["/data"]
EXPOSE 8790 8791
HEALTHCHECK --interval=30s --timeout=3s --start-period=5s CMD wget -qO- http://127.0.0.1:8790/healthz >/dev/null || exit 1
# Without it V8 lets the heap grow with the host's 32 GB and rarely collects.
CMD ["node", "--optimize-for-size", "src/server.js"]
