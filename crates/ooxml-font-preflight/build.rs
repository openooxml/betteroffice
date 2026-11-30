fn main() {
    if std::env::var("CARGO_CFG_TARGET_ARCH").as_deref() == Ok("wasm32")
        && std::env::var_os("CARGO_FEATURE_DOCX").is_some()
    {
        println!("cargo::rustc-link-arg-cdylib=-zstack-size=8388608");
    }
}
