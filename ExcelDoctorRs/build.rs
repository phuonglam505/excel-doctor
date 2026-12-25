fn main() {
    let config = slint_build::CompilerConfiguration::new()
        .with_style("fluent-light".into());
    slint_build::compile_with_config("ui/app.slint", config)
        .expect("Failed to compile ui/app.slint");

    #[cfg(windows)]
    {
        let mut res = winres::WindowsResource::new();
        res.set_icon("../assets/logo.ico");
        res.set("ProductName", "Excel Doctor");
        res.set("FileDescription", "Excel Doctor - Sửa lỗi & Tiện ích File Excel toàn diện");
        res.set("CompanyName", "hophuonglam@outlook.com");
        res.set("LegalCopyright", "Copyright (C) hophuonglam@outlook.com");
        res.set("OriginalFilename", "ExcelDoctor.exe");
        res.set("ProductVersion", "5.0.0.0");
        res.set("FileVersion", "5.0.0.0");
        if let Err(e) = res.compile() {
            println!("cargo:warning=winres failed: {}", e);
        }
    }
}
