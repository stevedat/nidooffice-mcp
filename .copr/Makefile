# Fedora COPR `make_srpm` entry point for nidooffice-mcp
# Invoked by COPR as: make -f .copr/Makefile srpm outdir="<OUTDIR>" spec="<SPEC>"
SHELL := /bin/bash
.PHONY: srpm

SPEC_SRC ?= packaging/rpm/nidooffice-mcp.spec
outdir ?= .

srpm:
	@set -euo pipefail; \
	for pkg in rpm-build nodejs npm tar gzip; do \
		rpm -q "$$pkg" >/dev/null 2>&1 || dnf -y install "$$pkg"; \
	done; \
	VERSION="$$(awk '/^Version:/ {print $$2; exit}' "$(SPEC_SRC)")"; \
	WORKDIR="$$(mktemp -d)"; \
	trap 'rm -rf "$$WORKDIR"' EXIT; \
	mkdir -p "$$WORKDIR/SOURCES" "$$WORKDIR/SPECS" "$$WORKDIR/SRPMS" "$$WORKDIR/BUILD_JS" "$(outdir)"; \
	cp "$(SPEC_SRC)" "$$WORKDIR/SPECS/nidooffice-mcp.spec"; \
	cp package.json package-lock.json tsconfig.json LICENSE README.md "$$WORKDIR/BUILD_JS/"; \
	cp -a src skills "$$WORKDIR/BUILD_JS/"; \
	( \
		cd "$$WORKDIR/BUILD_JS"; \
		npm ci --ignore-scripts --no-audit --no-fund; \
		npm run build; \
	); \
	STAGE="$$WORKDIR/nidooffice-mcp-$${VERSION}"; \
	mkdir -p "$$STAGE"; \
	cp package.json package-lock.json LICENSE README.md "$$STAGE/"; \
	cp -a "$$WORKDIR/BUILD_JS/dist" "$$STAGE/dist"; \
	cp -a skills "$$STAGE/skills"; \
	( \
		cd "$$STAGE"; \
		npm ci --omit=dev --ignore-scripts --no-audit --no-fund; \
		rm -f package-lock.json; \
	); \
	tar --sort=name --owner=0 --group=0 --numeric-owner \
		-czf "$$WORKDIR/SOURCES/nidooffice-mcp-$${VERSION}-bundle.tar.gz" \
		-C "$$WORKDIR" "nidooffice-mcp-$${VERSION}"; \
	rpmbuild -bs --define "_topdir $$WORKDIR" "$$WORKDIR/SPECS/nidooffice-mcp.spec"; \
	cp -f "$$WORKDIR"/SRPMS/nidooffice-mcp-*.src.rpm "$(outdir)/"; \
	ls -lh "$(outdir)"/nidooffice-mcp-*.src.rpm
