# Stage 1: build the Angular app
FROM node:20-alpine AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci
COPY . .
RUN npm run build -- --configuration=production

# Stage 2: run the Tanyo auth proxy, which also serves the built Angular app
FROM node:20-alpine
WORKDIR /app
COPY server ./server
COPY --from=build /app/dist/tanyo-app/browser ./dist/tanyo-app/browser

ENV PORT=80
EXPOSE 80
CMD ["node", "server/server.js"]
