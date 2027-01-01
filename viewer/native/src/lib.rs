use jni::objects::{JClass, JString};
use jni::sys::{jboolean, jint, jstring};
use jni::JNIEnv;
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::Path;

/// 把 panic 负载（`panic!` 的字符串或格式化结果）取出，附在错误文案后面，
/// 便于在真机上定位具体是哪一处解析逻辑崩溃，而不是只看到一句通用错误。
fn describe_panic(payload: &(dyn std::any::Any + Send), fallback: &str) -> String {
    if let Some(text) = payload.downcast_ref::<&str>() {
        return format!("{fallback}: {text}");
    }
    if let Some(text) = payload.downcast_ref::<String>() {
        return format!("{fallback}: {text}");
    }
    fallback.to_owned()
}

fn into_jni_string_or_throw(
    mut env: JNIEnv<'_>,
    result: std::thread::Result<Result<jstring, String>>,
    panic_message: &str,
) -> jstring {
    let message = match result {
        Ok(Ok(value)) => return value,
        Ok(Err(error)) => error,
        Err(payload) => describe_panic(payload.as_ref(), panic_message),
    };
    if env.exception_check().unwrap_or(false) {
        let _ = env.exception_clear();
    }
    if env.throw_new("java/io/IOException", message).is_err() {
        return std::ptr::null_mut();
    }
    std::ptr::null_mut()
}

#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_parse(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let json =
            jz_office_core::parse_path_to_json(Path::new(&path)).map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document parser failed")
}

#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_parseFirstViewport(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let json = jz_office_core::parse_path_scoped_to_json(
            Path::new(&path),
            jz_office_core::Scope::FirstViewport,
        )
        .map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document parser failed")
}

#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_metadata(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let json =
            jz_office_core::metadata_path_to_json(Path::new(&path)).map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document metadata reader failed")
}

#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_prewarmSearchIndex(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
) {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<(), String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        jz_office_core::prewarm_search_index(Path::new(&path)).map_err(|e| e.to_string())
    }));
    let message = match result {
        Ok(Ok(())) => return,
        Ok(Err(error)) => error,
        Err(_) => "Document search index prewarm failed".to_owned(),
    };
    if env.exception_check().unwrap_or(false) {
        let _ = env.exception_clear();
    }
    let _ = env.throw_new("java/io/IOException", message);
}

#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_search(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
    query: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let query: String = env.get_string(&query).map_err(|e| e.to_string())?.into();
        let json = jz_office_core::search_path_to_json(Path::new(&path), &query)
            .map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document search failed")
}

/// 按限额档案解析（`standard` / `large` / `extreme`），Android 默认使用 `large`
#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_parseWithProfile(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
    profile: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let profile: String = env.get_string(&profile).map_err(|e| e.to_string())?.into();
        let profile = jz_office_core::Profile::from_name(&profile).unwrap_or_default();
        let json = jz_office_core::parse_path_scoped_to_json_with_profile(
            Path::new(&path),
            jz_office_core::Scope::Full,
            profile,
        )
        .map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document parser failed")
}

/// 按限额档案解析首屏
#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_parseFirstViewportWithProfile(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
    profile: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let profile: String = env.get_string(&profile).map_err(|e| e.to_string())?.into();
        let profile = jz_office_core::Profile::from_name(&profile).unwrap_or_default();
        let json = jz_office_core::parse_path_scoped_to_json_with_profile(
            Path::new(&path),
            jz_office_core::Scope::FirstViewport,
            profile,
        )
        .map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document parser failed")
}

/// 带选项的检索：区分大小写、整词匹配、命中上限
#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_searchWithOptions(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
    query: JString<'_>,
    case_sensitive: jboolean,
    whole_word: jboolean,
    max_matches: jint,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let query: String = env.get_string(&query).map_err(|e| e.to_string())?.into();
        let options = jz_office_core::SearchOptions {
            case_sensitive: case_sensitive != 0,
            whole_word: whole_word != 0,
            max_matches: max_matches.max(0) as usize,
        };
        let json =
            jz_office_core::search_path_with_options_to_json(Path::new(&path), &query, options)
                .map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document search failed")
}

/// 保存编辑副本：源文件不改动，写出一份新的 OOXML 文件
#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_saveEditedCopy(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
    target: JString<'_>,
    edits_json: JString<'_>,
) {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<(), String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let target: String = env.get_string(&target).map_err(|e| e.to_string())?.into();
        let edits: String = env
            .get_string(&edits_json)
            .map_err(|e| e.to_string())?
            .into();
        let edits = jz_office_core::edit::edits_from_json(&edits).map_err(|e| e.to_string())?;
        jz_office_core::save_edited_copy(Path::new(&path), Path::new(&target), &edits)
            .map_err(|e| e.to_string())
    }));
    let message = match result {
        Ok(Ok(())) => return,
        Ok(Err(error)) => error,
        Err(_) => "Document save failed".to_owned(),
    };
    if env.exception_check().unwrap_or(false) {
        let _ = env.exception_clear();
    }
    let _ = env.throw_new("java/io/IOException", message);
}

/// 应用编辑后重新解析，返回新的文档模型 JSON（宿主无需重新打开文件）
#[no_mangle]
pub extern "system" fn Java_cn_jingzhuan_lib_office_NativeCore_editedJson(
    mut env: JNIEnv<'_>,
    _class: JClass<'_>,
    path: JString<'_>,
    edits_json: JString<'_>,
) -> jstring {
    let result = catch_unwind(AssertUnwindSafe(|| -> Result<jstring, String> {
        let path: String = env.get_string(&path).map_err(|e| e.to_string())?.into();
        let edits: String = env
            .get_string(&edits_json)
            .map_err(|e| e.to_string())?
            .into();
        let json = jz_office_core::edit::edited_json(
            Path::new(&path),
            &edits,
            jz_office_core::Scope::Full,
        )
        .map_err(|e| e.to_string())?;
        env.new_string(json)
            .map(JString::into_raw)
            .map_err(|e| e.to_string())
    }));
    into_jni_string_or_throw(env, result, "Document edit failed")
}
