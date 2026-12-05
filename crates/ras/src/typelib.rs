//! A reader for COM type libraries in the MSFT format (what MIDL writes into a `.tlb`, and what
//! `.dll` / `.olb` / `.ocx` / `.exe` files carry as their `TYPELIB` resource), for `ras typegen`
//! (spec §15.3). Only what the type definitions need is read: the types with their names, GUIDs
//! and help strings, the members of interfaces and dispinterfaces, the constants of enums and the
//! interfaces of coclasses. The layout follows the one Wine documents (`dlls/oleaut32/typelib.h`).

use std::fmt;

/// `TKIND_*`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TypeKind {
    Enum,
    Record,
    Module,
    Interface,
    Dispatch,
    CoClass,
    Alias,
    Union,
}

/// A `TYPEDESC`, with user-defined types resolved to a type of the library or an imported one.
#[derive(Clone, Debug, PartialEq)]
pub enum TypeDesc {
    /// A `VARTYPE` that refers to nothing (`VT_I4`, `VT_BSTR`, …).
    Base(u16),
    Ptr(Box<TypeDesc>),
    /// `SAFEARRAY(T)` and C arrays.
    Array(Box<TypeDesc>),
    /// A type of this library: its index.
    Local(usize),
    /// A type of another library: its GUID, when the library records it.
    Imported(Option<Guid>),
}

pub const VT_I2: u16 = 2;
pub const VT_I4: u16 = 3;
pub const VT_R4: u16 = 4;
pub const VT_R8: u16 = 5;
pub const VT_CY: u16 = 6;
pub const VT_DATE: u16 = 7;
pub const VT_BSTR: u16 = 8;
pub const VT_DISPATCH: u16 = 9;
pub const VT_ERROR: u16 = 10;
pub const VT_BOOL: u16 = 11;
pub const VT_VARIANT: u16 = 12;
pub const VT_UNKNOWN: u16 = 13;
pub const VT_DECIMAL: u16 = 14;
pub const VT_I1: u16 = 16;
pub const VT_UI1: u16 = 17;
pub const VT_UI2: u16 = 18;
pub const VT_UI4: u16 = 19;
pub const VT_I8: u16 = 20;
pub const VT_INT: u16 = 22;
pub const VT_UINT: u16 = 23;
pub const VT_VOID: u16 = 24;
pub const VT_HRESULT: u16 = 25;
pub const VT_PTR: u16 = 26;
pub const VT_SAFEARRAY: u16 = 27;
pub const VT_CARRAY: u16 = 28;
pub const VT_USERDEFINED: u16 = 29;
pub const VT_LPSTR: u16 = 30;
pub const VT_LPWSTR: u16 = 31;

pub const PARAMFLAG_FOUT: u32 = 0x2;
pub const PARAMFLAG_FLCID: u32 = 0x4;
pub const PARAMFLAG_FRETVAL: u32 = 0x8;
pub const PARAMFLAG_FOPT: u32 = 0x10;
pub const PARAMFLAG_FHASDEFAULT: u32 = 0x20;

pub const INVOKE_FUNC: u32 = 1;
pub const INVOKE_PROPERTYGET: u32 = 2;
pub const INVOKE_PROPERTYPUT: u32 = 4;
pub const INVOKE_PROPERTYPUTREF: u32 = 8;

pub const FUNCFLAG_FRESTRICTED: u32 = 0x1;
pub const VARFLAG_FREADONLY: u32 = 0x1;
pub const VARFLAG_FRESTRICTED: u32 = 0x80;
pub const TYPEFLAG_FRESTRICTED: u32 = 0x200;
pub const IMPLTYPEFLAG_FDEFAULT: u32 = 0x1;
pub const IMPLTYPEFLAG_FSOURCE: u32 = 0x2;

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub struct Guid(pub [u8; 16]);

impl fmt::Display for Guid {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let b = &self.0;
        write!(
            f,
            "{{{:08X}-{:04X}-{:04X}-{:02X}{:02X}-{:02X}{:02X}{:02X}{:02X}{:02X}{:02X}}}",
            u32::from_le_bytes([b[0], b[1], b[2], b[3]]),
            u16::from_le_bytes([b[4], b[5]]),
            u16::from_le_bytes([b[6], b[7]]),
            b[8],
            b[9],
            b[10],
            b[11],
            b[12],
            b[13],
            b[14],
            b[15]
        )
    }
}

impl fmt::Debug for Guid {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        fmt::Display::fmt(self, f)
    }
}

/// The value of a constant or of a default argument.
#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Int(i64),
    Float(f64),
    Str(String),
    Bool(bool),
    /// A value of another type (a date, a currency, …): its `VARTYPE`.
    Other(u16),
}

#[derive(Clone, Debug)]
pub struct Param {
    pub name: String,
    pub ty: TypeDesc,
    pub flags: u32,
    pub default: Option<Value>,
}

#[derive(Clone, Debug)]
pub struct Func {
    pub name: String,
    pub memid: i32,
    pub invkind: u32,
    pub flags: u32,
    pub ret: TypeDesc,
    pub params: Vec<Param>,
    /// The number of trailing optional `VARIANT` arguments (`cParamsOpt`); -1: a `SAFEARRAY`
    /// of the rest (`vararg`).
    pub optional: i32,
    pub doc: Option<String>,
}

#[derive(Clone, Debug)]
pub struct Var {
    pub name: String,
    pub flags: u32,
    pub ty: TypeDesc,
    /// The value of a constant (the members of an enum).
    pub value: Option<Value>,
    pub doc: Option<String>,
}

#[derive(Clone, Debug)]
pub struct ImplType {
    pub ty: TypeDesc,
    pub flags: u32,
}

#[derive(Clone, Debug)]
pub struct TypeInfo {
    pub kind: TypeKind,
    pub name: String,
    pub guid: Option<Guid>,
    pub flags: u32,
    pub doc: Option<String>,
    pub funcs: Vec<Func>,
    pub vars: Vec<Var>,
    /// The base interface of an interface, the interfaces of a coclass, the type an alias names.
    pub impls: Vec<ImplType>,
}

#[derive(Clone, Debug)]
pub struct TypeLib {
    pub name: String,
    pub guid: Option<Guid>,
    pub doc: Option<String>,
    pub version: (u16, u16),
    pub types: Vec<TypeInfo>,
}

/// Reads a type library: a `.tlb` file, or a PE file (`.dll`, `.olb`, `.ocx`, `.exe`) with a
/// `TYPELIB` resource (the first one).
pub fn read(bytes: &[u8]) -> Result<TypeLib, String> {
    if bytes.starts_with(b"MSFT") {
        return Msft::new(bytes)?.read();
    }
    if bytes.starts_with(b"MZ") {
        let data = pe_typelib(bytes)?;
        if data.starts_with(b"MSFT") {
            return Msft::new(data)?.read();
        }
        if data.starts_with(b"SLTG") {
            return Err(SLTG.into());
        }
        return Err("the TYPELIB resource is not a type library".into());
    }
    if bytes.starts_with(b"SLTG") {
        return Err(SLTG.into());
    }
    Err("not a type library (.tlb) or a file with one (.dll, .olb, .ocx, .exe)".into())
}

const SLTG: &str = "the type library is in the old SLTG format, which is not supported";

// ---- PE resources ---------------------------------------------------------------------------

fn u16_at(b: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(b.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(b: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(b.get(at..at + 4)?.try_into().ok()?))
}

fn i32_at(b: &[u8], at: usize) -> Option<i32> {
    u32_at(b, at).map(|v| v as i32)
}

/// The data of the first `TYPELIB` resource of a PE file.
fn pe_typelib(b: &[u8]) -> Result<&[u8], String> {
    let bad = || "a PE file without a type library (no TYPELIB resource)".to_string();
    let pe = u32_at(b, 0x3c).ok_or_else(bad)? as usize;
    if b.get(pe..pe + 4) != Some(b"PE\0\0") {
        return Err(bad());
    }
    let coff = pe + 4;
    let sections = u16_at(b, coff + 2).ok_or_else(bad)? as usize;
    let opt_size = u16_at(b, coff + 16).ok_or_else(bad)? as usize;
    let opt = coff + 20;
    let dirs = match u16_at(b, opt).ok_or_else(bad)? {
        0x10b => opt + 96,
        0x20b => opt + 112,
        _ => return Err(bad()),
    };
    let rsrc_rva = u32_at(b, dirs + 2 * 8).ok_or_else(bad)?;
    if rsrc_rva == 0 {
        return Err(bad());
    }
    let table = opt + opt_size;
    let to_offset = |rva: u32| -> Option<usize> {
        (0..sections).find_map(|i| {
            let s = table + i * 40;
            let size = u32_at(b, s + 8)?.max(u32_at(b, s + 16)?);
            let va = u32_at(b, s + 12)?;
            let raw = u32_at(b, s + 20)?;
            (rva >= va && rva < va + size).then(|| (raw + (rva - va)) as usize)
        })
    };
    let base = to_offset(rsrc_rva).ok_or_else(bad)?;
    // The entries of a resource directory: (name or id, offset of the data or subdirectory).
    let entries = |dir: usize| -> Vec<(Result<String, u32>, u32)> {
        let named = u16_at(b, dir + 12).unwrap_or(0) as usize;
        let ids = u16_at(b, dir + 14).unwrap_or(0) as usize;
        (0..named + ids)
            .filter_map(|i| {
                let e = dir + 16 + i * 8;
                let name = u32_at(b, e)?;
                let data = u32_at(b, e + 4)?;
                let key = if name & 0x8000_0000 != 0 {
                    let s = base + (name & 0x7fff_ffff) as usize;
                    let len = u16_at(b, s)? as usize;
                    let units: Vec<u16> =
                        (0..len).filter_map(|k| u16_at(b, s + 2 + k * 2)).collect();
                    Ok(String::from_utf16_lossy(&units))
                } else {
                    Err(name)
                };
                Some((key, data))
            })
            .collect()
    };
    let sub = |data: u32| (data & 0x8000_0000 != 0).then(|| base + (data & 0x7fff_ffff) as usize);
    let (_, types) = entries(base)
        .into_iter()
        .find(|(k, _)| k.as_ref().is_ok_and(|n| n.eq_ignore_ascii_case("TYPELIB")))
        .ok_or_else(bad)?;
    let names = sub(types).ok_or_else(bad)?;
    let (_, langs) = entries(names).into_iter().next().ok_or_else(bad)?;
    let mut data = langs;
    // A name has its languages under it; take the first.
    if let Some(dir) = sub(data) {
        data = entries(dir).into_iter().next().ok_or_else(bad)?.1;
    }
    let entry = base + data as usize;
    let rva = u32_at(b, entry).ok_or_else(bad)?;
    let size = u32_at(b, entry + 4).ok_or_else(bad)? as usize;
    let at = to_offset(rva).ok_or_else(bad)?;
    b.get(at..at + size).ok_or_else(bad)
}

// ---- MSFT -----------------------------------------------------------------------------------

#[derive(Clone, Copy, Default)]
struct Seg {
    offset: usize,
    length: usize,
}

struct Msft<'a> {
    b: &'a [u8],
    header: usize,
    type_offsets: Vec<usize>,
    typeinfo: Seg,
    impinfo: Seg,
    reftab: Seg,
    guidtab: Seg,
    nametab: Seg,
    stringtab: Seg,
    typdesc: Seg,
    custdata: Seg,
    encoding: &'static encoding_rs::Encoding,
}

const TYPEINFO_SIZE: usize = 100;

impl<'a> Msft<'a> {
    fn new(b: &'a [u8]) -> Result<Msft<'a>, String> {
        let short = || "the type library is cut short".to_string();
        let varflags = u32_at(b, 0x14).ok_or_else(short)?;
        let count = i32_at(b, 0x20).ok_or_else(short)?.max(0) as usize;
        let mut at = 0x54;
        if varflags & 0x100 != 0 {
            at += 4;
        }
        let mut type_offsets = Vec::with_capacity(count);
        for i in 0..count {
            type_offsets.push(i32_at(b, at + i * 4).ok_or_else(short)? as usize);
        }
        at += count * 4;
        let seg = |i: usize| -> Result<Seg, String> {
            let s = at + i * 16;
            Ok(Seg {
                offset: i32_at(b, s).ok_or_else(short)?.max(0) as usize,
                length: i32_at(b, s + 4).ok_or_else(short)?.max(0) as usize,
            })
        };
        let lcid = u32_at(b, 0x0c).unwrap_or(0);
        let encoding = match lcid & 0x3ff {
            0x11 => encoding_rs::SHIFT_JIS,
            0x04 if lcid == 0x0404 || lcid == 0x0c04 => encoding_rs::BIG5,
            0x04 => encoding_rs::GBK,
            0x12 => encoding_rs::EUC_KR,
            0x19 | 0x22 | 0x23 | 0x02 => encoding_rs::WINDOWS_1251,
            _ => encoding_rs::WINDOWS_1252,
        };
        Ok(Msft {
            b,
            header: 0,
            type_offsets,
            typeinfo: seg(0)?,
            impinfo: seg(1)?,
            reftab: seg(3)?,
            guidtab: seg(5)?,
            nametab: seg(7)?,
            stringtab: seg(8)?,
            typdesc: seg(9)?,
            custdata: seg(11)?,
            encoding,
        })
    }

    fn i32(&self, at: usize) -> i32 {
        i32_at(self.b, at).unwrap_or(-1)
    }

    fn i16(&self, at: usize) -> i16 {
        u16_at(self.b, at).map(|v| v as i16).unwrap_or(-1)
    }

    fn decode(&self, bytes: &[u8]) -> String {
        self.encoding
            .decode_without_bom_handling(bytes)
            .0
            .into_owned()
    }

    fn name(&self, offset: i32) -> String {
        if offset < 0 {
            return String::new();
        }
        let at = self.nametab.offset + offset as usize;
        let len = (self.i32(at + 8) & 0xff) as usize;
        self.b
            .get(at + 12..at + 12 + len)
            .map(|s| self.decode(s))
            .unwrap_or_default()
    }

    fn string(&self, offset: i32) -> Option<String> {
        if offset < 0 {
            return None;
        }
        let at = self.stringtab.offset + offset as usize;
        let len = self.i16(at).max(0) as usize;
        let s = self.decode(self.b.get(at + 2..at + 2 + len)?);
        (!s.is_empty()).then_some(s)
    }

    fn guid(&self, offset: i32) -> Option<Guid> {
        if offset < 0 {
            return None;
        }
        let at = self.guidtab.offset + offset as usize;
        Some(Guid(self.b.get(at..at + 16)?.try_into().ok()?))
    }

    /// A type a `hreftype` names.
    fn href(&self, href: i32) -> TypeDesc {
        if href < 0 {
            return TypeDesc::Imported(None);
        }
        if href & 1 == 0 {
            return TypeDesc::Local(href as usize / TYPEINFO_SIZE);
        }
        // MSFT_ImpInfo { flags, oImpFile, oGuid }: oGuid is a GUID when flags has 0x10000.
        let at = self.impinfo.offset + (href as usize & !3);
        let flags = self.i32(at);
        let guid = if flags & 0x10000 != 0 {
            self.guid(self.i32(at + 8))
        } else {
            None
        };
        TypeDesc::Imported(guid)
    }

    fn typedesc(&self, t: i32) -> TypeDesc {
        if t < 0 {
            return TypeDesc::Base((t & 0x0fff) as u16);
        }
        let at = self.typdesc.offset + t as usize;
        if at + 8 > self.typdesc.offset + self.typdesc.length {
            return TypeDesc::Base(VT_VARIANT);
        }
        let vt = self.i16(at) as u16 & 0x0fff;
        match vt {
            VT_PTR | VT_SAFEARRAY => {
                let inner = if self.i16(at + 6) < 0 {
                    TypeDesc::Base(self.i16(at + 4) as u16 & 0x0fff)
                } else {
                    self.typedesc(self.i32(at + 4) & 0x7fff_ffff)
                };
                if vt == VT_PTR {
                    TypeDesc::Ptr(Box::new(inner))
                } else {
                    TypeDesc::Array(Box::new(inner))
                }
            }
            VT_CARRAY => {
                // ARRAYDESC { TYPEDESC tdescElem (int); USHORT cDims; … } in the array table,
                // which follows no fixed segment in every library: the element type only.
                TypeDesc::Array(Box::new(TypeDesc::Base(VT_VARIANT)))
            }
            VT_USERDEFINED => self.href(self.i32(at + 4)),
            _ => TypeDesc::Base(vt),
        }
    }

    fn value(&self, v: i32) -> Option<Value> {
        if v < 0 {
            let vt = ((v as u32 & 0x7c00_0000) >> 26) as u16;
            let n = (v & 0x03ff_ffff) as i64;
            return Some(match vt {
                VT_BOOL => Value::Bool(n != 0),
                VT_R4 | VT_R8 => Value::Float(n as f64),
                _ => Value::Int(n),
            });
        }
        let at = self.custdata.offset + v as usize;
        let vt = self.i16(at) as u16;
        let d = at + 2;
        Some(match vt {
            VT_I2 => Value::Int(self.i16(d) as i64),
            VT_I4 | VT_INT | VT_ERROR => Value::Int(self.i32(d) as i64),
            VT_UI1 | VT_I1 => Value::Int(*self.b.get(d)? as i64),
            VT_UI2 => Value::Int(self.i16(d) as u16 as i64),
            VT_UI4 | VT_UINT => Value::Int(self.i32(d) as u32 as i64),
            VT_BOOL => Value::Bool(self.i16(d) != 0),
            VT_R4 => {
                Value::Float(f32::from_le_bytes(self.b.get(d..d + 4)?.try_into().ok()?) as f64)
            }
            VT_R8 => Value::Float(f64::from_le_bytes(self.b.get(d..d + 8)?.try_into().ok()?)),
            VT_CY => Value::Float(
                i64::from_le_bytes(self.b.get(d..d + 8)?.try_into().ok()?) as f64 / 10000.0,
            ),
            VT_I8 => Value::Int(i64::from_le_bytes(self.b.get(d..d + 8)?.try_into().ok()?)),
            VT_BSTR => {
                let len = self.i32(d);
                if len < 0 {
                    Value::Str(String::new())
                } else {
                    Value::Str(self.decode(self.b.get(d + 4..d + 4 + len as usize)?))
                }
            }
            other => Value::Other(other),
        })
    }

    fn read(&self) -> Result<TypeLib, String> {
        let h = self.header;
        let mut types = Vec::with_capacity(self.type_offsets.len());
        for i in 0..self.type_offsets.len() {
            types.push(self.type_info(self.typeinfo.offset + i * TYPEINFO_SIZE)?);
        }
        let version = self.i32(h + 0x18) as u32;
        Ok(TypeLib {
            name: self.name(self.i32(h + 0x38)),
            guid: self.guid(self.i32(h + 0x08)),
            doc: self.string(self.i32(h + 0x24)),
            version: ((version & 0xffff) as u16, (version >> 16) as u16),
            types,
        })
    }

    fn type_info(&self, at: usize) -> Result<TypeInfo, String> {
        let kind = match self.i32(at) & 0xf {
            0 => TypeKind::Enum,
            1 => TypeKind::Record,
            2 => TypeKind::Module,
            3 => TypeKind::Interface,
            4 => TypeKind::Dispatch,
            5 => TypeKind::CoClass,
            6 => TypeKind::Alias,
            7 => TypeKind::Union,
            k => return Err(format!("unknown kind of type {k}")),
        };
        let members = self.i32(at + 24);
        let (n_funcs, n_vars) = (
            (members & 0xffff) as usize,
            ((members >> 16) & 0xffff) as usize,
        );
        let impl_count = self.i16(at + 76).max(0) as usize;
        let data1 = self.i32(at + 84);
        let mut info = TypeInfo {
            kind,
            name: self.name(self.i32(at + 52)),
            guid: self.guid(self.i32(at + 44)),
            flags: self.i32(at + 48) as u32,
            doc: self.string(self.i32(at + 60)),
            funcs: Vec::new(),
            vars: Vec::new(),
            impls: Vec::new(),
        };
        match kind {
            TypeKind::CoClass => {
                let mut r = data1;
                let mut guard = 0;
                while r >= 0 && guard < 256 {
                    let rec = self.reftab.offset + r as usize;
                    info.impls.push(ImplType {
                        ty: self.href(self.i32(rec)),
                        flags: self.i32(rec + 4) as u32,
                    });
                    r = self.i32(rec + 12);
                    guard += 1;
                }
            }
            TypeKind::Interface | TypeKind::Dispatch if impl_count > 0 || data1 >= 0 => {
                if data1 != -1 {
                    info.impls.push(ImplType {
                        ty: self.href(data1),
                        flags: 0,
                    });
                }
            }
            TypeKind::Alias => info.impls.push(ImplType {
                ty: self.typedesc(data1),
                flags: 0,
            }),
            _ => {}
        }
        let mem = self.i32(at + 4);
        if mem >= 0 && n_funcs + n_vars > 0 {
            self.members(mem as usize, n_funcs, n_vars, &mut info);
        }
        Ok(info)
    }

    fn members(&self, offset: usize, n_funcs: usize, n_vars: usize, info: &mut TypeInfo) {
        let infolen = self.i32(offset).max(0) as usize;
        let tail = offset + infolen;
        let total = n_funcs + n_vars;
        let mut rec = offset + 4;
        let mut previous_name = String::new();
        for i in 0..n_funcs {
            let reclen = (self.i32(rec) & 0xffff) as usize;
            let fkccic = self.i32(rec + 16) as u32;
            let nargs = self.i16(rec + 20).max(0) as usize;
            let nopt = self.i16(rec + 22) as i32;
            let mut optional = reclen as i64 - nargs as i64 * 12;
            if fkccic & 0x1000 != 0 {
                optional -= nargs as i64 * 4;
            }
            let doc = (optional > 28)
                .then(|| self.string(self.i32(rec + 28)))
                .flatten();
            let name_offset = self.i32(tail + (total + i + 1) * 4);
            let name = if name_offset == -1 {
                previous_name.clone()
            } else {
                self.name(name_offset)
            };
            let params_at = rec + reclen - nargs * 12;
            let defaults_at = params_at - nargs * 4;
            let mut params = Vec::with_capacity(nargs);
            for j in 0..nargs {
                let p = params_at + j * 12;
                let flags = self.i32(p + 8) as u32;
                let default = if flags & PARAMFLAG_FHASDEFAULT != 0 && fkccic & 0x1000 != 0 {
                    self.value(self.i32(defaults_at + j * 4))
                } else {
                    None
                };
                params.push(Param {
                    name: self.name(self.i32(p + 4)),
                    ty: self.typedesc(self.i32(p)),
                    flags,
                    default,
                });
            }
            info.funcs.push(Func {
                name: name.clone(),
                memid: self.i32(tail + (i + 1) * 4),
                invkind: (fkccic >> 3) & 0xf,
                flags: self.i32(rec + 8) as u32 & 0xffff,
                ret: self.typedesc(self.i32(rec + 4)),
                params,
                optional: nopt,
                doc,
            });
            previous_name = name;
            rec += reclen.max(4);
        }
        // The variables: their records follow those of the functions.
        let mut rec = offset + 4 + self.i32(tail + (total * 2 + n_funcs + 1) * 4).max(0) as usize;
        for i in 0..n_vars {
            let reclen = (self.i32(rec) & 0xff) as usize;
            let kind = self.i16(rec + 12);
            let raw = self.i32(rec + 16);
            info.vars.push(Var {
                name: self.name(self.i32(tail + (2 * n_funcs + n_vars + i + 1) * 4)),
                flags: self.i32(rec + 8) as u32 & 0xffff,
                ty: self.typedesc(self.i32(rec + 4)),
                // VAR_CONST
                value: (kind == 2).then(|| self.value(raw)).flatten(),
                doc: (reclen > 24)
                    .then(|| self.string(self.i32(rec + 24)))
                    .flatten(),
            });
            rec += reclen.max(4);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fixture(name: &str) -> Vec<u8> {
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/typelib");
        std::fs::read(dir.join(name)).unwrap()
    }

    #[test]
    fn a_dual_interface_its_properties_and_its_coclass() {
        let lib = read(&fixture("TestComServer.tlb")).unwrap();
        assert_eq!(lib.name, "TestComServerLib");
        assert_eq!(lib.doc.as_deref(), Some("TestComServer 1.0 Type library"));
        assert_eq!(
            lib.guid.unwrap().to_string(),
            "{5A3E1D1D-947A-44AC-9B03-5C37D5F5FFFC}"
        );
        assert_eq!(lib.version, (1, 0));
        let server = lib
            .types
            .iter()
            .find(|t| t.name == "ITestComServer")
            .unwrap();
        assert_eq!(server.kind, TypeKind::Interface);
        // `[propget] HRESULT id([out, retval] UINT *pid)`
        let id = &server.funcs[0];
        assert_eq!(
            (id.name.as_str(), id.memid, id.invkind),
            ("id", 10, INVOKE_PROPERTYGET)
        );
        assert_eq!(id.doc.as_deref(), Some("returns the id of the server"));
        assert_eq!(id.ret, TypeDesc::Base(VT_HRESULT));
        assert_eq!(id.params[0].flags, PARAMFLAG_FOUT | PARAMFLAG_FRETVAL);
        assert_eq!(
            id.params[0].ty,
            TypeDesc::Ptr(Box::new(TypeDesc::Base(VT_UINT)))
        );
        // `HRESULT do_cy([in, defaultvalue(32.78)] CURRENCY *value)`
        let cy = server.funcs.iter().find(|f| f.name == "do_cy").unwrap();
        assert_eq!(cy.params[0].default, Some(Value::Float(32.78)));
        // `HRESULT MixedInOut([in] int a, [out] int *b, [in] int c, [out] int *d)`
        let mixed = server
            .funcs
            .iter()
            .find(|f| f.name == "MixedInOut")
            .unwrap();
        let names: Vec<&str> = mixed.params.iter().map(|p| p.name.as_str()).collect();
        assert_eq!(names, ["a", "b", "c", "d"]);
        assert_eq!(mixed.params[1].flags, PARAMFLAG_FOUT);
        // The structure, and the coclass with its default and event interfaces.
        assert!(lib
            .types
            .iter()
            .any(|t| t.kind == TypeKind::Record && t.name == "MYCOLOR"));
        let class = lib
            .types
            .iter()
            .find(|t| t.kind == TypeKind::CoClass)
            .unwrap();
        assert_eq!(class.name, "TestComServer");
        let names: Vec<(String, u32)> = class
            .impls
            .iter()
            .map(|i| match &i.ty {
                TypeDesc::Local(n) => (lib.types[*n].name.clone(), i.flags),
                other => (format!("{other:?}"), i.flags),
            })
            .collect();
        assert_eq!(
            names,
            [
                ("ITestComServer".to_string(), IMPLTYPEFLAG_FDEFAULT),
                (
                    "ITestComServerEvents".to_string(),
                    IMPLTYPEFLAG_FDEFAULT | IMPLTYPEFLAG_FSOURCE
                )
            ]
        );
    }

    #[test]
    fn a_dispinterface_has_its_properties_as_variables() {
        let lib = read(&fixture("TestDispServer.tlb")).unwrap();
        let disp = lib
            .types
            .iter()
            .find(|t| t.name == "DTestDispServer")
            .unwrap();
        assert_eq!(disp.kind, TypeKind::Dispatch);
        let vars: Vec<(&str, bool)> = disp
            .vars
            .iter()
            .map(|v| (v.name.as_str(), v.flags & VARFLAG_FREADONLY != 0))
            .collect();
        assert_eq!(vars, [("id", true), ("name", false)]);
        let eval = disp.funcs.iter().find(|f| f.name == "eval").unwrap();
        assert_eq!(eval.ret, TypeDesc::Base(VT_VARIANT));
        // Its base is IDispatch (in stdole), if any is recorded.
        assert!(disp
            .impls
            .iter()
            .all(|i| matches!(i.ty, TypeDesc::Imported(_))));
    }

    /// A PE file with `data` as its resource `TYPELIB` 1 (language 0).
    fn pe_with_typelib(data: &[u8]) -> Vec<u8> {
        let mut b = vec![0u8; 0x400];
        b[0..2].copy_from_slice(b"MZ");
        b[0x3c..0x40].copy_from_slice(&0x80u32.to_le_bytes());
        b[0x80..0x84].copy_from_slice(b"PE\0\0");
        let coff = 0x84;
        b[coff + 2..coff + 4].copy_from_slice(&1u16.to_le_bytes()); // one section
        b[coff + 16..coff + 18].copy_from_slice(&224u16.to_le_bytes()); // optional header (PE32)
        let opt = coff + 20;
        b[opt..opt + 2].copy_from_slice(&0x10bu16.to_le_bytes());
        let rva = 0x1000u32;
        // Data directory 2: the resources.
        b[opt + 96 + 16..opt + 96 + 20].copy_from_slice(&rva.to_le_bytes());
        let section = opt + 224;
        b[section..section + 5].copy_from_slice(b".rsrc");
        // The resource section, at file offset 0x200.
        let raw = 0x200usize;
        let mut r = Vec::new();
        let dir = |r: &mut Vec<u8>, named: u16, ids: u16| {
            r.extend_from_slice(&[0u8; 12]);
            r.extend_from_slice(&named.to_le_bytes());
            r.extend_from_slice(&ids.to_le_bytes());
        };
        // Root: one named entry ("TYPELIB") → names directory at 0x18.
        dir(&mut r, 1, 0);
        r.extend_from_slice(&(0x8000_0000u32 | 0x60).to_le_bytes()); // name string at 0x60
        r.extend_from_slice(&(0x8000_0000u32 | 0x18).to_le_bytes());
        // Names: id 1 → languages at 0x30.
        dir(&mut r, 0, 1);
        r.extend_from_slice(&1u32.to_le_bytes());
        r.extend_from_slice(&(0x8000_0000u32 | 0x30).to_le_bytes());
        // Languages: 0 → data entry at 0x48.
        dir(&mut r, 0, 1);
        r.extend_from_slice(&0u32.to_le_bytes());
        r.extend_from_slice(&0x48u32.to_le_bytes());
        // Data entry: RVA and size of the data at 0x80.
        r.extend_from_slice(&(rva + 0x80).to_le_bytes());
        r.extend_from_slice(&(data.len() as u32).to_le_bytes());
        r.extend_from_slice(&[0u8; 8]);
        r.resize(0x60, 0);
        r.extend_from_slice(&7u16.to_le_bytes());
        for c in "TYPELIB".encode_utf16() {
            r.extend_from_slice(&c.to_le_bytes());
        }
        r.resize(0x80, 0);
        r.extend_from_slice(data);
        let size = r.len() as u32;
        b[section + 8..section + 12].copy_from_slice(&size.to_le_bytes());
        b[section + 12..section + 16].copy_from_slice(&rva.to_le_bytes());
        b[section + 16..section + 20].copy_from_slice(&size.to_le_bytes());
        b[section + 20..section + 24].copy_from_slice(&(raw as u32).to_le_bytes());
        b.truncate(raw);
        b.extend_from_slice(&r);
        b
    }

    #[test]
    fn the_type_library_of_a_dll_is_its_typelib_resource() {
        let tlb = fixture("mylib.tlb");
        let lib = read(&pe_with_typelib(&tlb)).unwrap();
        assert_eq!(lib.name, "TestLib");
        assert_eq!(lib.types.len(), 3);
        // Not a type library.
        let err = read(&pe_with_typelib(b"nothing")).unwrap_err();
        assert!(err.contains("TYPELIB"), "{err}");
        assert!(read(b"hello").is_err());
        let mut no_rsrc = pe_with_typelib(&tlb);
        no_rsrc[0x84 + 20 + 96 + 16..0x84 + 20 + 96 + 20].fill(0);
        assert!(read(&no_rsrc).unwrap_err().contains("no TYPELIB"));
    }
}
