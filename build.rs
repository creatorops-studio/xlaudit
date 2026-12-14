// Match the usual Linux main-thread stack reservation on x64 MSVC.
// Deep but supported formula chains need headroom in debug builds.
// This changes only the CLI PE header, not compiler or machine settings.
fn main() {
    if std::env::var("TARGET").as_deref() == Ok("x86_64-pc-windows-msvc") {
        println!("cargo:rustc-link-arg-bin=xlaudit=/STACK:8388608");
    }
}
