mod common;
use common::ComGuard;

use windows::core::GUID;
use wincom::ComObject;

#[test]
fn test_app_autocad_docs() {
    let _com = ComGuard::init().expect("CoInitialize failed");

    let app = match ComObject::new_from_active("AutoCAD.Application") {
        Ok(app) => app,
        Err(e) => {
            eprintln!("skip: AutoCAD not running or not installed: {e}");
            return;
        }
    };

    let docs_variant = match app.get_property("Documents") {
        Ok(v) => v,
        Err(e) => {
            eprintln!("skip: cannot read Documents: {e}");
            return;
        }
    };

    let docs_dispatch = match docs_variant.to_idispatch() {
        Ok(d) => d,
        Err(e) => {
            eprintln!("Documents is not an IDispatch: {e}");
            return;
        }
    };

    if let Err(e) = print_type_info(&docs_dispatch) {
        eprintln!("GetTypeInfo failed (non-fatal): {e}");
    }

    let docs = ComObject::from_dispatch(docs_dispatch, GUID::zeroed());
    match docs.get_property("Count").and_then(|v| v.to_u32()) {
        Ok(count) => println!("documents count = {count}"),
        Err(e) => println!("cannot read documents.count: {e}"),
    }
}

fn print_type_info(disp: &windows::Win32::System::Com::IDispatch) -> wincom::Result<()> {
    unsafe {
        let info = disp.GetTypeInfo(0, 0)?;
        let attr_ptr = info.GetTypeAttr()?;
        let _guard = TypeAttrGuard { info: &info, ptr: attr_ptr };
        let attr = *attr_ptr;
        println!("type GUID = {:?}", attr.guid);
        println!("cFuncs    = {}", attr.cFuncs);
        println!("cVars     = {}", attr.cVars);
    }
    Ok(())
}

struct TypeAttrGuard<'a> {
    info: &'a windows::Win32::System::Com::ITypeInfo,
    ptr: *mut windows::Win32::System::Com::TYPEATTR,
}

impl Drop for TypeAttrGuard<'_> {
    fn drop(&mut self) {
        unsafe { self.info.ReleaseTypeAttr(self.ptr) };
    }
}