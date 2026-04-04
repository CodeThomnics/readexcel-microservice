FROM rust:1.94.1-alpine3.23 AS builder

WORKDIR /app

RUN apk upgrade --no-cache && \
    apk add --no-cache build-base musl-dev openssl-dev perl pkgconfig

COPY Cargo.toml Cargo.lock ./
COPY src ./src

RUN cargo build --release

FROM rust:1.94.1-alpine3.23 AS debug

WORKDIR /app

RUN apk upgrade --no-cache && \
    apk add --no-cache build-base musl-dev openssl-dev perl pkgconfig
RUN cargo install cargo-watch

COPY Cargo.toml Cargo.lock ./
COPY src ./src
COPY ["Digtale Wedstrijdformulier Template.xlsx", "./Digtale Wedstrijdformulier Template.xlsx"]

EXPOSE 8080

CMD ["cargo", "watch", "-w", "src", "-w", "Cargo.toml", "-w", "Cargo.lock", "-x", "run -- serve --host 0.0.0.0 --port 8080"]

FROM alpine:3.23

WORKDIR /app

RUN apk add --no-cache ca-certificates

COPY --from=builder /app/target/release/readexcel_microservice /usr/local/bin/readexcel_microservice
COPY ["Digtale Wedstrijdformulier Template.xlsx", "./Digtale Wedstrijdformulier Template.xlsx"]

EXPOSE 8080

CMD ["readexcel_microservice", "serve", "--host", "0.0.0.0", "--port", "8080"]