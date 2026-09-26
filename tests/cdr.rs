mod common;
use common::ComGuard;

use wincom::ComObject;

#[test]
fn test_app_cdr_height() {
    let _com = ComGuard::init().expect("CoInitialize failed");

    let app = match ComObject::new_from_active("CorelDRAW.Application") {
        Ok(app) => app,
        Err(e) => {
            eprintln!("skip: CorelDRAW not running or not installed: {e}");
            return;
        }
    };

    match app.get_property("Height").and_then(|v| v.to_u32()) {
        Ok(h) => println!("height = {h}"),
        Err(e) => println!("cannot read Height: {e}"),
    }
}

#[test]
fn test_app_cdr_clsid() {
    let _com = ComGuard::init().expect("CoInitialize failed");

    let app = match ComObject::new_from_active("CorelDRAW.Application") {
        Ok(app) => app,
        Err(e) => {
            eprintln!("skip: CorelDRAW not running or not installed: {e}");
            return;
        }
    };

    println!("CorelDRAW.Application CLSID = {:?}", app.iid());
}