// Gives ras.exe a larger stack, and embeds the icon (assets/ras.ico, the same picture as the VS Code extension's
// editors/vscode/images/icon.png) and the version information in ras.exe.
fn main() {
    println!("cargo:rerun-if-changed=assets/ras.ico");
    if std::env::var("CARGO_CFG_TARGET_OS").as_deref() != Ok("windows") {
        return;
    }
    // The main thread's stack: 8 MB, as on Linux and macOS (Windows gives 1 MB). `run` matches
    // every command in one function, whose frame in a debug build is larger than 1 MB allows.
    if std::env::var("CARGO_CFG_TARGET_ENV").as_deref() == Ok("msvc") {
        println!("cargo:rustc-link-arg-bins=/STACK:8388608");
    } else {
        println!("cargo:rustc-link-arg-bins=-Wl,--stack,8388608");
    }
    let mut res = winresource::WindowsResource::new();
    res.set_icon("assets/ras.ico");
    res.set(
        "FileDescription",
        "RAS: a TypeScript-like language that transpiles to VBA",
    );
    res.set("ProductName", "RAS");
    if let Err(e) = res.compile() {
        panic!("could not embed the icon in ras.exe: {e}");
    }
}
