//! `ras setup`: the Excel setting "Trust access to the VBA project object model" (the registry
//! value `AccessVBOM`), which the live sync needs (spec §14.2).

use crate::SyncError;

/// The setting of one installed version of Excel.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbomSetting {
    /// The Office version (`16.0`).
    pub version: String,
    /// The user's own setting (`HKCU\Software\Microsoft\Office\<version>\Excel\Security`);
    /// `None` when it is not set (off).
    pub user: Option<u32>,
    /// A value set by policy (`Software\Policies\…`, of the user or of the machine), which wins
    /// over the user's own.
    pub policy: Option<u32>,
}

impl VbomSetting {
    /// Whether access is trusted, policy first.
    pub fn trusted(&self) -> bool {
        self.policy.or(self.user).is_some_and(|v| v != 0)
    }
}

/// The key of the user's setting, below `HKEY_CURRENT_USER`.
pub fn key_path(version: &str) -> String {
    format!("Software\\Microsoft\\Office\\{version}\\Excel\\Security")
}

#[cfg(windows)]
mod imp {
    use super::{key_path, VbomSetting};
    use crate::disp::wide;
    use crate::SyncError;
    use windows::core::{PCWSTR, PWSTR};
    use windows::Win32::Foundation::ERROR_SUCCESS;
    use windows::Win32::System::Registry::{
        RegCloseKey, RegCreateKeyExW, RegEnumKeyExW, RegGetValueW, RegOpenKeyExW, RegSetValueExW,
        HKEY, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE, KEY_READ, KEY_SET_VALUE, REG_DWORD,
        REG_OPTION_NON_VOLATILE, RRF_RT_REG_DWORD,
    };

    fn dword(root: HKEY, key: &str, value: &str) -> Option<u32> {
        let key = wide(key);
        let value = wide(value);
        let mut data: u32 = 0;
        let mut size = std::mem::size_of::<u32>() as u32;
        let status = unsafe {
            RegGetValueW(
                root,
                PCWSTR(key.as_ptr()),
                PCWSTR(value.as_ptr()),
                RRF_RT_REG_DWORD,
                None,
                Some(&mut data as *mut u32 as *mut std::ffi::c_void),
                Some(&mut size),
            )
        };
        (status == ERROR_SUCCESS).then_some(data)
    }

    /// The Office versions that have Excel settings for this user (`16.0`, `15.0` …).
    fn versions() -> Vec<String> {
        let office = wide("Software\\Microsoft\\Office");
        let mut key = HKEY::default();
        let status = unsafe {
            RegOpenKeyExW(
                HKEY_CURRENT_USER,
                PCWSTR(office.as_ptr()),
                None,
                KEY_READ,
                &mut key,
            )
        };
        if status != ERROR_SUCCESS {
            return Vec::new();
        }
        let mut out = Vec::new();
        for index in 0.. {
            let mut name = [0u16; 256];
            let mut len = name.len() as u32;
            let status = unsafe {
                RegEnumKeyExW(
                    key,
                    index,
                    Some(PWSTR(name.as_mut_ptr())),
                    &mut len,
                    None,
                    None,
                    None,
                    None,
                )
            };
            if status != ERROR_SUCCESS {
                break;
            }
            let name = String::from_utf16_lossy(&name[..len as usize]);
            let is_version = name.split('.').count() == 2
                && name
                    .split('.')
                    .all(|p| !p.is_empty() && p.bytes().all(|b| b.is_ascii_digit()));
            if is_version {
                out.push(name);
            }
        }
        unsafe {
            let _ = RegCloseKey(key);
        }
        out.retain(|v| {
            let excel = wide(&format!("Software\\Microsoft\\Office\\{v}\\Excel"));
            let mut k = HKEY::default();
            let found = unsafe {
                RegOpenKeyExW(
                    HKEY_CURRENT_USER,
                    PCWSTR(excel.as_ptr()),
                    None,
                    KEY_READ,
                    &mut k,
                )
            } == ERROR_SUCCESS;
            if found {
                unsafe {
                    let _ = RegCloseKey(k);
                }
            }
            found
        });
        out.sort_by(|a, b| {
            let n = |v: &str| v.split('.').next().and_then(|p| p.parse::<u32>().ok());
            n(b).cmp(&n(a))
        });
        out
    }

    pub fn settings() -> Result<Vec<VbomSetting>, SyncError> {
        Ok(versions()
            .into_iter()
            .map(|version| {
                let policy_key =
                    format!("Software\\Policies\\Microsoft\\Office\\{version}\\Excel\\Security");
                VbomSetting {
                    user: dword(HKEY_CURRENT_USER, &key_path(&version), "AccessVBOM"),
                    policy: dword(HKEY_CURRENT_USER, &policy_key, "AccessVBOM")
                        .or_else(|| dword(HKEY_LOCAL_MACHINE, &policy_key, "AccessVBOM")),
                    version,
                }
            })
            .collect())
    }

    /// Sets the DWORD `name` of `HKEY_CURRENT_USER\<path>` (the key exists).
    pub fn set_existing(path: &str, name: &str, data: u32) -> bool {
        let key_name = wide(path);
        let mut key = HKEY::default();
        let opened = unsafe {
            RegOpenKeyExW(
                HKEY_CURRENT_USER,
                PCWSTR(key_name.as_ptr()),
                None,
                KEY_SET_VALUE,
                &mut key,
            )
        };
        if opened != ERROR_SUCCESS {
            return false;
        }
        let value = wide(name);
        let bytes = data.to_le_bytes();
        let status =
            unsafe { RegSetValueExW(key, PCWSTR(value.as_ptr()), None, REG_DWORD, Some(&bytes)) };
        unsafe {
            let _ = RegCloseKey(key);
        }
        status == ERROR_SUCCESS
    }

    /// The VBE's error trapping set to Break on Unhandled Errors while `start` runs, and back
    /// to what it was.
    pub fn break_on_unhandled<T>(start: impl FnOnce() -> T) -> T {
        // VBA 7.1 (Office 2010 and later) and VBA 6 (Office 2007).
        let keys: Vec<&str> = [
            "Software\\Microsoft\\VBA\\7.1\\Common",
            "Software\\Microsoft\\VBA\\6.0\\Common",
        ]
        .into_iter()
        .filter(|k| dword(HKEY_CURRENT_USER, k, "BreakOnServerErrors") == Some(1))
        .filter(|k| set_existing(k, "BreakOnServerErrors", 0))
        .collect();
        let started = start();
        for k in keys {
            set_existing(k, "BreakOnServerErrors", 1);
        }
        started
    }

    pub fn set(version: &str, on: bool) -> Result<(), SyncError> {
        let path = key_path(version);
        let key_name = wide(&path);
        let mut key = HKEY::default();
        let status = unsafe {
            RegCreateKeyExW(
                HKEY_CURRENT_USER,
                PCWSTR(key_name.as_ptr()),
                None,
                PCWSTR::null(),
                REG_OPTION_NON_VOLATILE,
                KEY_SET_VALUE,
                None,
                &mut key,
                None,
            )
        };
        if status != ERROR_SUCCESS {
            return Err(SyncError::Failed(format!(
                "HKEY_CURRENT_USER\\{path}: 0x{:08X}",
                status.0
            )));
        }
        let value = wide("AccessVBOM");
        let data = u32::from(on).to_le_bytes();
        let status =
            unsafe { RegSetValueExW(key, PCWSTR(value.as_ptr()), None, REG_DWORD, Some(&data)) };
        unsafe {
            let _ = RegCloseKey(key);
        }
        if status != ERROR_SUCCESS {
            return Err(SyncError::Failed(format!(
                "HKEY_CURRENT_USER\\{path}\\AccessVBOM: 0x{:08X}",
                status.0
            )));
        }
        Ok(())
    }
}

/// The setting of each version of Excel installed for this user, newest first (empty when none
/// is found). [`SyncError::Unsupported`] off Windows.
pub fn vbom_settings() -> Result<Vec<VbomSetting>, SyncError> {
    #[cfg(windows)]
    {
        imp::settings()
    }
    #[cfg(not(windows))]
    {
        Err(SyncError::Unsupported)
    }
}

/// Runs `start` (which starts an Excel and has its VBE read its options) with the VBE's error
/// trapping set to "Break on Unhandled Errors", then sets the user's option back. The VBE reads
/// the option once and does not write it back, so only that Excel has it. With the default
/// "Break in Class Module", an error that leaves a class module stops there even when the
/// caller handles it, and `Application.Run` then fails with error 40040 (spec §14.12.7).
pub fn with_break_on_unhandled_errors<T>(start: impl FnOnce() -> T) -> T {
    #[cfg(windows)]
    {
        imp::break_on_unhandled(start)
    }
    #[cfg(not(windows))]
    {
        start()
    }
}

/// Turns the user's setting of `version` on or off. Excel reads it when it starts.
pub fn set_vbom(version: &str, on: bool) -> Result<(), SyncError> {
    #[cfg(windows)]
    {
        imp::set(version, on)
    }
    #[cfg(not(windows))]
    {
        let _ = (version, on);
        Err(SyncError::Unsupported)
    }
}
