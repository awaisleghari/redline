#!/usr/bin/env bash
set -euo pipefail
version=1.100.1
toolchain="$version"
if [[ "$(rustc +stable --version)" == "rustc $version "* ]]; then
  toolchain=stable
else
  rustup toolchain install "$version" --profile minimal --no-self-update
fi
rustup default "$toolchain"
case "$1" in
  native) ;;
  wasm) rustup target add wasm32-unknown-unknown ;;
  clippy) rustup component add clippy ;;
  *) exit 2 ;;
esac
rustc --version
[[ "$(rustc --version)" == "rustc $version "* ]]
