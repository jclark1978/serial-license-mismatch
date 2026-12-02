#!/usr/bin/env sh
# Build dist/serial-license-mismatch.tgz for platforms that import a skill as one archive.
set -e
cd "$(dirname "$0")"
mkdir -p dist
tar -czf dist/serial-license-mismatch.tgz --transform 's,^,serial-license-mismatch/,' \
  SKILL.md README.md scripts/slm.py tests/make_fixture.py legacy/SKILL.v1.md
echo "dist/serial-license-mismatch.tgz"
