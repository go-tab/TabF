GO ?= go
VERSION ?= dev
LDFLAGS := -s -w -X main.version=$(VERSION)
BINARY := bin/tabf

.PHONY: all generate check test build clean

all: check build

generate:
	$(GO) generate ./...

check: generate
	@test -z "$$(gofmt -l .)" || (echo '请先运行 gofmt -w .'; exit 1)
	@git diff --exit-code -- cmd/tabf/plugins_gen.go || (echo '插件清单已过期，请提交 cmd/tabf/plugins_gen.go'; exit 1)
	$(GO) vet ./...
	$(GO) test ./...
	CGO_ENABLED=0 $(GO) build ./...

test:
	$(GO) test ./...

build:
	CGO_ENABLED=0 $(GO) build -ldflags "$(LDFLAGS)" -o $(BINARY) ./cmd/tabf

clean:
	rm -rf bin
