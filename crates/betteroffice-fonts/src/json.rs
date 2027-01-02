pub(crate) struct Container {
    object: bool,
    first: bool,
}

pub(crate) struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
    depth: usize,
}

impl<'a> Reader<'a> {
    pub fn new(bytes: &'a [u8]) -> Self {
        Self {
            bytes,
            at: 0,
            depth: 0,
        }
    }

    fn location(&self, message: &str, end: usize) -> String {
        let prefix = &self.bytes[..end];
        let line = 1 + prefix.iter().filter(|&&b| b == b'\n').count();
        let column = prefix.iter().rev().take_while(|&&b| b != b'\n').count();
        format!("{message} at line {line} column {column}")
    }

    pub fn error(&self, message: &str) -> String {
        self.location(message, self.at)
    }

    pub fn unexpected(&self, message: &str) -> String {
        self.location(message, (self.at + 1).min(self.bytes.len()))
    }

    fn byte(&self) -> Option<u8> {
        self.bytes.get(self.at).copied()
    }

    fn take(&mut self, byte: u8) -> bool {
        if self.byte() == Some(byte) {
            self.at += 1;
            true
        } else {
            false
        }
    }

    pub fn peek(&mut self) -> Option<u8> {
        while matches!(self.byte(), Some(b' ' | b'\r' | b'\n' | b'\t')) {
            self.at += 1;
        }
        self.byte()
    }

    pub fn finish(&mut self) -> Result<(), String> {
        match self.peek() {
            None => Ok(()),
            _ => Err(self.unexpected("trailing characters")),
        }
    }

    pub fn open(&mut self) -> Container {
        let object = self.peek() == Some(b'{');
        self.at += 1;
        Container {
            object,
            first: true,
        }
    }

    pub fn next_entry(&mut self, container: &mut Container, ignored: bool) -> Result<bool, String> {
        let (end, eof, separator) = if container.object {
            (b'}', "EOF while parsing an object", "expected `,` or `}`")
        } else {
            (b']', "EOF while parsing a list", "expected `,` or `]`")
        };
        if self.peek().is_none() {
            return Err(self.error(eof));
        }
        if self.take(end) {
            return Ok(false);
        }
        if !container.first {
            if !self.take(b',') {
                return Err(self.unexpected(separator));
            }
            if !ignored && self.peek() == Some(end) {
                return Err(self.unexpected("trailing comma"));
            }
        }
        container.first = false;
        if container.object {
            match self.peek() {
                Some(b'"') => {}
                None => return Err(self.error("EOF while parsing a value")),
                _ => return Err(self.unexpected("key must be a string")),
            }
            if ignored {
                self.quoted(true)?;
                self.colon()?;
            }
        }
        Ok(true)
    }

    pub fn entries(
        &mut self,
        mut read: impl FnMut(&mut Self, Option<String>) -> Result<(), String>,
    ) -> Result<(), String> {
        if self.depth == 127 {
            return Err(self.unexpected("recursion limit exceeded"));
        }
        self.depth += 1;
        let mut container = self.open();
        while self.next_entry(&mut container, false)? {
            let key = container.object.then(|| self.string()).transpose()?;
            read(self, key)?;
        }
        self.depth -= 1;
        Ok(())
    }

    pub fn colon(&mut self) -> Result<(), String> {
        if self.peek().is_none() {
            return Err(self.error("EOF while parsing an object"));
        }
        if !self.take(b':') {
            return Err(self.unexpected("expected `:`"));
        }
        Ok(())
    }

    pub fn string(&mut self) -> Result<String, String> {
        self.quoted(false)
    }

    pub fn quoted(&mut self, ignored: bool) -> Result<String, String> {
        self.at += 1;
        let mut text = Vec::new();
        while let Some(byte) = self.byte() {
            self.at += 1;
            match byte {
                b'"' => {
                    return String::from_utf8(text)
                        .map_err(|_| self.error("invalid unicode code point"));
                }
                b'\\' => {
                    let escape = self
                        .byte()
                        .ok_or_else(|| self.error("EOF while parsing a string"))?;
                    self.at += 1;
                    match escape {
                        b'"' | b'/' | b'\\' => text.push(escape),
                        b'b' => text.push(8),
                        b'f' => text.push(12),
                        b'n' => text.push(b'\n'),
                        b'r' => text.push(b'\r'),
                        b't' => text.push(b'\t'),
                        b'u' if ignored => {
                            self.hex()?;
                        }
                        b'u' => {
                            let ch = self.unicode()?;
                            text.extend_from_slice(ch.encode_utf8(&mut [0; 4]).as_bytes());
                        }
                        _ => return Err(self.error("invalid escape")),
                    }
                }
                0..=31 => {
                    let message =
                        "control character (\\u0000-\\u001F) found while parsing a string";
                    return Err(self.location(message, self.at - usize::from(ignored)));
                }
                _ if ignored => {}
                _ => text.push(byte),
            }
        }
        Err(self.error("EOF while parsing a string"))
    }

    fn hex(&mut self) -> Result<u32, String> {
        let start = self.at;
        self.at = (start + 4).min(self.bytes.len());
        if self.at - start != 4 {
            return Err(self.error("EOF while parsing a string"));
        }
        let mut code = 0;
        for &byte in &self.bytes[start..self.at] {
            let digit = char::from(byte)
                .to_digit(16)
                .ok_or_else(|| self.error("invalid escape"))?;
            code = code * 16 + digit;
        }
        Ok(code)
    }

    fn unicode(&mut self) -> Result<char, String> {
        let high = self.hex()?;
        if let Some(ch) = char::from_u32(high) {
            return Ok(ch);
        }
        if high >= 0xdc00 {
            return Err(self.error("lone leading surrogate in hex escape"));
        }
        if !self.take(b'\\') || !self.take(b'u') {
            return Err(if self.byte().is_none() {
                self.error("EOF while parsing a string")
            } else {
                self.unexpected("unexpected end of hex escape")
            });
        }
        let low = self.hex()?;
        if !(0xdc00..=0xdfff).contains(&low) {
            return Err(self.error("lone leading surrogate in hex escape"));
        }
        Ok(char::from_u32(0x10000 + (high - 0xd800) * 1024 + low - 0xdc00).unwrap())
    }

    fn digits(&mut self) -> Result<(), String> {
        match self.byte() {
            Some(b'0'..=b'9') => {}
            Some(_) => return Err(self.unexpected("invalid number")),
            None => return Err(self.error("EOF while parsing a value")),
        }
        while matches!(self.byte(), Some(b'0'..=b'9')) {
            self.at += 1;
        }
        Ok(())
    }

    pub fn literal(&mut self) -> Result<&'a str, String> {
        let Some(byte) = self.peek() else {
            return Err(self.error("EOF while parsing a value"));
        };
        let start = self.at;
        let word = match byte {
            b'n' => "null",
            b't' => "true",
            b'f' => "false",
            b'-' | b'0'..=b'9' => {
                self.take(b'-');
                if self.take(b'0') {
                    if matches!(self.byte(), Some(b'0'..=b'9')) {
                        return Err(self.unexpected("invalid number"));
                    }
                } else {
                    self.digits()?;
                }
                if self.take(b'.') {
                    self.digits()?;
                }
                if self.take(b'e') || self.take(b'E') {
                    if !self.take(b'+') {
                        self.take(b'-');
                    }
                    self.digits()?;
                }
                return Ok(std::str::from_utf8(&self.bytes[start..self.at]).unwrap());
            }
            _ => return Err(self.unexpected("expected value")),
        };
        for byte in word.bytes() {
            if !self.take(byte) {
                return Err(if self.byte().is_none() {
                    self.error("EOF while parsing a value")
                } else {
                    self.unexpected("expected ident")
                });
            }
        }
        Ok(word)
    }
}
