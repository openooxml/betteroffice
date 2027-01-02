//! The text that shared workbooks store: JSON, equal to the byte in every release. A hidden door
//! between our own crates, not an API.
//!
//! Keys of cell formats and the fingerprint of a workbook are hashes of this text. The order of the
//! fields, their names and what is left out therefore never change.

pub use ooxml_drawingml::json::{
    OldText, ReadOldText, Record, TextReader, from_text, read_whole, to_checked_text, to_text,
    unknown, write_list,
};

/// One table for a record: its fields in the order of the stored text. `omit` leaves a field out
/// while it has its default value; `default` and `omit` read a missing one as that value, `own` as
/// the record's. Fields that are not stored stand behind `without`, so a new one does not compile
/// until the table says what becomes of it. `write` in front makes the writer alone; `closed`
/// refuses fields the table does not have.
#[doc(hidden)]
#[macro_export]
macro_rules! old_text_record {
    (write $ty:ident {
        $($field:ident $name:literal $($rule:ident)?),+ $(,)?
    } $(without { $($left:ident),+ $(,)? })?) => {
        impl $crate::old_text::OldText for $ty {
            fn write_text(&self, out: &mut String) {
                let Self { $($field,)+ $($($left: _,)+)? } = self;
                let mut record = $crate::old_text::Record::new(out);
                $($crate::old_text_record!(@write record $field $name $($rule)?);)+
                record.end();
            }
        }
    };
    (closed $ty:ident { $($field:ident $name:literal $($rule:ident)?),+ $(,)? }) => {
        $crate::old_text_record!(write $ty { $($field $name $($rule)?,)+ });

        impl $crate::old_text::ReadOldText for $ty {
            fn read(r: &mut $crate::old_text::TextReader<'_>) -> Result<Self, String> {
                Ok($crate::old_text_fields!(closed r => $ty { $($field $name $($rule)?,)+ }))
            }
        }
    };
    (@write $record:ident $field:ident $name:literal omit) => {
        $record.field_unless_default($name, $field)
    };
    (@write $record:ident $field:ident $name:literal $($rule:ident)?) => {
        $record.field($name, $field)
    };
    ($ty:ident {
        $($field:ident $name:literal $($rule:ident)?),+ $(,)?
    } $(without { $($left:ident),+ $(,)? })?) => {
        $crate::old_text_record!(write $ty {
            $($field $name $($rule)?,)+
        } $(without { $($left),+ })?);

        impl $crate::old_text::ReadOldText for $ty {
            fn read(r: &mut $crate::old_text::TextReader<'_>) -> Result<Self, String> {
                Ok($crate::old_text_fields!(r => $ty {
                    $($field $name $($rule)?,)+
                } $(without { $($left),+ })?))
            }
        }
    };
}

/// The value that the record standing in the reader makes; an error leaves the function. `= read`
/// behind a name takes the value with that function, and then the field has to be there unless
/// `default` follows.
#[doc(hidden)]
#[macro_export]
macro_rules! old_text_fields {
    (closed $r:ident => $($table:tt)+) => {
        $crate::old_text_fields!(@read refuse_field $r => $($table)+)
    };
    (@read $other:ident $r:ident => $($ty:ident)::+ {
        $($field:ident $name:literal $(= $how:ident)? $($rule:ident)?),+ $(,)?
    } $(without { $($left:ident),+ $(,)? })?) => {{
        $(let mut $field = None;)+
        $r.record(|r, name| match name {
            $($name if $field.is_some() => {
                Err(concat!("duplicate field `", $name, "`").to_owned())
            }
            $name => {
                $field = Some($crate::old_text_fields!(@value r $($how)?)?);
                Ok(())
            })+
            _ => r.$other(name),
        })?;
        $($ty)::+ {
            $($field: $crate::old_text_fields!(@field $field $name [$($how)?] $($rule)?),)+
            $($($left: Default::default(),)+)?
        }
    }};
    (@value $r:ident) => {
        $crate::old_text::ReadOldText::read($r)
    };
    (@value $r:ident $how:ident) => {
        $how($r)
    };
    (@field $field:ident $name:literal []) => {
        $field
            .or_else($crate::old_text::ReadOldText::absent)
            .ok_or_else(|| concat!("missing field `", $name, "`").to_owned())?
    };
    (@field $field:ident $name:literal [$how:ident]) => {
        $field.ok_or_else(|| concat!("missing field `", $name, "`").to_owned())?
    };
    (@field $field:ident $name:literal [$($how:ident)?] own) => {
        $field.unwrap_or_else(|| Self::default().$field)
    };
    (@field $field:ident $name:literal [$($how:ident)?] $rule:ident) => {
        $field.unwrap_or_default()
    };
    ($r:ident => $($table:tt)+) => {
        $crate::old_text_fields!(@read skip_field $r => $($table)+)
    };
}

/// The words of a choice without values.
#[doc(hidden)]
#[macro_export]
macro_rules! old_text_words {
    ($ty:ident { $($variant:ident $name:literal),+ $(,)? }) => {
        impl $crate::old_text::OldText for $ty {
            fn write_text(&self, out: &mut String) {
                out.push_str(match self {
                    $(Self::$variant => concat!("\"", $name, "\"")),+
                });
            }
        }

        impl $crate::old_text::ReadOldText for $ty {
            fn read(r: &mut $crate::old_text::TextReader<'_>) -> Result<Self, String> {
                let word = r.str()?;
                match word.as_str() {
                    $($name => Ok(Self::$variant),)+
                    _ => Err($crate::old_text::unknown("variant", &word)),
                }
            }
        }
    };
}
