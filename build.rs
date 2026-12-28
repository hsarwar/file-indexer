fn main() -> Result<(), Box<dyn std::error::Error>> {
    const ICON: &str = "assets/icons/app.ico";
    println!("cargo:rerun-if-changed={ICON}");
    if std::env::var_os("CARGO_CFG_WINDOWS").is_some() {
        winresource::WindowsResource::new()
            .set_icon(ICON)
            .compile()?;
    }
    Ok(())
}
