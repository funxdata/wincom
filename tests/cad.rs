mod common;
use common::ComGuard;

use wincom::ComObject;

#[test]
fn test_app_autocad() {
    let _com = ComGuard::init().expect("CoInitialize failed");

    let app = match ComObject::new_from_active("AutoCAD.Application") {
        Ok(app) => app,
        Err(e) => {
            eprintln!("skip: AutoCAD not running or not installed: {e}");
            return;
        }
    };

    match app.get_property("Version").and_then(|v| v.to_string()) {
        Ok(v) => println!("version = {v}"),
        Err(e) => println!("cannot read Version: {e}"),
    }

    match app.get_property("Width").and_then(|v| v.to_u32()) {
        Ok(w) => println!("width = {w}"),
        Err(e) => println!("cannot read Width: {e}"),
    }

    // 注意：会真的把 AutoCAD 关掉。第一次跑建议先注释。
    // match app.invoke_method("Quit", Vec::new()) {
    //     Ok(_) => println!("Quit invoked"),
    //     Err(e) => println!("Quit failed: {e}"),
    // }
}