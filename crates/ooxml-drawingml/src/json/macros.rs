/// Builds a [`Value`](super::Value) as JSON writes it. A value takes what stands there; a name is one
/// literal, one constant or an expression in brackets.
#[doc(hidden)]
#[macro_export]
macro_rules! __json {
    (@item $list:ident) => {};
    (@item $list:ident null $(, $($rest:tt)*)?) => {
        $list.push($crate::json::Value::Null);
        $($crate::__json!(@item $list $($rest)*);)?
    };
    (@item $list:ident [$($items:tt)*] $(, $($rest:tt)*)?) => {
        $list.push($crate::__json!([$($items)*]));
        $($crate::__json!(@item $list $($rest)*);)?
    };
    (@item $list:ident {$($fields:tt)*} $(, $($rest:tt)*)?) => {
        $list.push($crate::__json!({$($fields)*}));
        $($crate::__json!(@item $list $($rest)*);)?
    };
    (@item $list:ident $value:expr $(, $($rest:tt)*)?) => {
        $list.push($crate::json::Value::from($value));
        $($crate::__json!(@item $list $($rest)*);)?
    };
    (@field $record:ident) => {};
    (@field $record:ident $name:tt: null $(, $($rest:tt)*)?) => {
        $record.insert(::std::string::String::from($name), $crate::json::Value::Null);
        $($crate::__json!(@field $record $($rest)*);)?
    };
    (@field $record:ident $name:tt: [$($items:tt)*] $(, $($rest:tt)*)?) => {
        $record.insert(::std::string::String::from($name), $crate::__json!([$($items)*]));
        $($crate::__json!(@field $record $($rest)*);)?
    };
    (@field $record:ident $name:tt: {$($fields:tt)*} $(, $($rest:tt)*)?) => {
        $record.insert(::std::string::String::from($name), $crate::__json!({$($fields)*}));
        $($crate::__json!(@field $record $($rest)*);)?
    };
    (@field $record:ident $name:tt: $value:expr $(, $($rest:tt)*)?) => {
        $record.insert(::std::string::String::from($name), $crate::json::Value::from($value));
        $($crate::__json!(@field $record $($rest)*);)?
    };
    (null) => {
        $crate::json::Value::Null
    };
    ([$($items:tt)*]) => {{
        #[allow(unused_mut, clippy::vec_init_then_push)]
        let mut list = ::std::vec::Vec::<$crate::json::Value>::new();
        $crate::__json!(@item list $($items)*);
        $crate::json::Value::Array(list)
    }};
    ({$($fields:tt)*}) => {{
        #[allow(unused_mut)]
        let mut record = $crate::json::Map::<::std::string::String, $crate::json::Value>::new();
        $crate::__json!(@field record $($fields)*);
        $crate::json::Value::Object(record)
    }};
    ($value:expr) => {
        $crate::json::Value::from($value)
    };
}
