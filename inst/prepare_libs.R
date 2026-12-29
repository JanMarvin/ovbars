# Update the crates and bundle them in src/rust/vendor.tar.xz. Run it from the
# folder of the package.
stopifnot(file.exists("src/rust/Cargo.toml"))

# an IDE does not always know the folders of Homebrew and rustup
Sys.setenv(PATH = paste(
  c(Sys.getenv("PATH"), "/opt/homebrew/bin", "/usr/local/bin", path.expand("~/.cargo/bin")),
  collapse = .Platform$path.sep
))

# leftovers of a local build would make cargo use the old bundled crates
unlink(c("src/.cargo", "src/rust/vendor"), recursive = TRUE)

# take the latest crates that still support the rust-version of Cargo.toml, older
# versions of cargo ignore this setting
cargo_version <- strsplit(system2("cargo", "--version", stdout = TRUE), " ")[[1]][2]
if (package_version(cargo_version) < "1.84") stop("cargo 1.84 or later is required to update the crates")
Sys.setenv(CARGO_RESOLVER_INCOMPATIBLE_RUST_VERSIONS = "fallback")
stopifnot(system2("cargo", c("update", "--manifest-path", "src/rust/Cargo.toml")) == 0)

stopifnot(system2(
  "cargo",
  c("vendor", "--locked", "--manifest-path", "src/rust/Cargo.toml", "src/rust/vendor"),
  stdout = FALSE
) == 0)

# keeps the ._ files of macOS out of the archive
Sys.setenv(COPYFILE_DISABLE = "1")
stopifnot(system2("tar", c("-cJf", "src/rust/vendor.tar.xz", "-C", "src/rust", "vendor")) == 0)
unlink("src/rust/vendor", recursive = TRUE)

message("src/rust/vendor.tar.xz: ", round(file.size("src/rust/vendor.tar.xz") / 1024^2, 1), " MB")
