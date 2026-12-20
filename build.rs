fn main() {
    #[cfg(windows)]
    winresource::WindowsResource::new()
        .set_icon("assets/ecan-logger.ico")
        .compile()
        .unwrap();
}
