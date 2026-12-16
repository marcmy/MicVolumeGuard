use super::{needs_restore, Config, Target};
use std::{
    collections::{HashMap, HashSet},
    fs::{self, OpenOptions},
    io::Write,
    sync::mpsc::{self, SyncSender},
    time::{Duration, Instant},
};
use windows::{
    core::{implement, w, Result, GUID, PCWSTR},
    Win32::{
        Foundation::{CloseHandle, GetLastError, ERROR_ALREADY_EXISTS, HANDLE, PROPERTYKEY},
        Media::Audio::{
            eCapture, eCommunications, eConsole, EDataFlow, ERole,
            Endpoints::{
                IAudioEndpointVolume, IAudioEndpointVolumeCallback,
                IAudioEndpointVolumeCallback_Impl,
            },
            IMMDevice, IMMDeviceEnumerator, IMMNotificationClient, IMMNotificationClient_Impl,
            MMDeviceEnumerator, AUDIO_VOLUME_NOTIFICATION_DATA, DEVICE_STATE,
        },
        System::{
            Com::{
                CoCreateInstance, CoInitializeEx, CoTaskMemFree, CoUninitialize, CLSCTX_ALL,
                COINIT_MULTITHREADED,
            },
            SystemInformation::GetLocalTime,
            Threading::{
                CreateMutexW, GetCurrentProcess, SetPriorityClass, ABOVE_NORMAL_PRIORITY_CLASS,
                HIGH_PRIORITY_CLASS, NORMAL_PRIORITY_CLASS,
            },
        },
    },
};

const CONTEXT: GUID = GUID::from_u128(0x7ea016a5_7aaf_4711_80e7_9ff9138b9a7b);
const RECOVERY: Duration = Duration::from_secs(30);

// Core Audio callbacks must never block, unregister themselves or perform audio calls.
// A bounded channel coalesces bursts of notifications; the owner thread performs all work.
#[implement(IAudioEndpointVolumeCallback)]
struct VolumeEvents(SyncSender<()>);
impl IAudioEndpointVolumeCallback_Impl for VolumeEvents_Impl {
    fn OnNotify(&self, data: *mut AUDIO_VOLUME_NOTIFICATION_DATA) -> Result<()> {
        // A non-null notification pointer is valid for the duration of this callback.
        if !data.is_null() && unsafe { (*data).guidEventContext != CONTEXT } {
            let _ = self.0.try_send(());
        }
        Ok(())
    }
}

#[implement(IMMNotificationClient)]
struct DeviceEvents(SyncSender<()>);
impl DeviceEvents {
    fn signal(&self) -> Result<()> {
        let _ = self.0.try_send(());
        Ok(())
    }
}
impl IMMNotificationClient_Impl for DeviceEvents_Impl {
    fn OnDeviceStateChanged(&self, _: &PCWSTR, _: DEVICE_STATE) -> Result<()> {
        self.signal()
    }
    fn OnDeviceAdded(&self, _: &PCWSTR) -> Result<()> {
        self.signal()
    }
    fn OnDeviceRemoved(&self, _: &PCWSTR) -> Result<()> {
        self.signal()
    }
    fn OnDefaultDeviceChanged(&self, flow: EDataFlow, role: ERole, _: &PCWSTR) -> Result<()> {
        if flow == eCapture && (role == eConsole || role == eCommunications) {
            self.signal()?;
        }
        Ok(())
    }
    fn OnPropertyValueChanged(&self, _: &PCWSTR, _: &PROPERTYKEY) -> Result<()> {
        Ok(())
    }
}

struct Com;
impl Com {
    fn init() -> Result<Self> {
        unsafe {
            CoInitializeEx(None, COINIT_MULTITHREADED).ok()?;
        }
        Ok(Self)
    }
}
impl Drop for Com {
    fn drop(&mut self) {
        unsafe {
            CoUninitialize();
        }
    }
}

struct Instance(HANDLE);
impl Instance {
    fn acquire() -> Result<Option<Self>> {
        // Same named object as the original PowerShell guard: cannot run both simultaneously.
        let h = unsafe { CreateMutexW(None, false, w!("Local\\MicVolumeGuard_Global"))? };
        let exists = unsafe { GetLastError() } == ERROR_ALREADY_EXISTS;
        let guard = Self(h);
        Ok(if exists { None } else { Some(guard) })
    }
}
impl Drop for Instance {
    fn drop(&mut self) {
        let _ = unsafe { CloseHandle(self.0) };
    }
}

struct Subscription {
    volume: IAudioEndpointVolume,
    callback: IAudioEndpointVolumeCallback,
}
impl Subscription {
    fn new(device: &IMMDevice, tx: &SyncSender<()>) -> Result<Self> {
        let volume: IAudioEndpointVolume = unsafe { device.Activate(CLSCTX_ALL, None)? };
        let callback: IAudioEndpointVolumeCallback = VolumeEvents(tx.clone()).into();
        unsafe {
            volume.RegisterControlChangeNotify(&callback)?;
        }
        Ok(Self { volume, callback })
    }
}
impl Drop for Subscription {
    fn drop(&mut self) {
        let _ = unsafe { self.volume.UnregisterControlChangeNotify(&self.callback) };
    }
}

struct Devices {
    enumerator: IMMDeviceEnumerator,
    callback: IMMNotificationClient,
}
impl Devices {
    fn new(tx: &SyncSender<()>) -> Result<Self> {
        let enumerator: IMMDeviceEnumerator =
            unsafe { CoCreateInstance(&MMDeviceEnumerator, None, CLSCTX_ALL)? };
        let callback: IMMNotificationClient = DeviceEvents(tx.clone()).into();
        unsafe {
            enumerator.RegisterEndpointNotificationCallback(&callback)?;
        }
        Ok(Self {
            enumerator,
            callback,
        })
    }
    fn default(&self, role: ERole) -> Result<(String, IMMDevice)> {
        let device = unsafe { self.enumerator.GetDefaultAudioEndpoint(eCapture, role)? };
        let id = unsafe { device.GetId()? };
        let result = unsafe { id.to_string() };
        unsafe {
            CoTaskMemFree(Some(id.0.cast()));
        }
        // An invalid UTF-16 ID is an unexpected system error rather than a usable endpoint.
        let id = result.map_err(|_| {
            windows::core::Error::from_hresult(windows::core::HRESULT(0x80070057u32 as i32))
        })?;
        Ok((id, device))
    }
}
impl Drop for Devices {
    fn drop(&mut self) {
        let _ = unsafe {
            self.enumerator
                .UnregisterEndpointNotificationCallback(&self.callback)
        };
    }
}

pub fn log(c: &Config, level: &str, message: &str) {
    if c.log.as_os_str().is_empty() {
        return;
    }
    if let Some(parent) = c.log.parent() {
        if !parent.as_os_str().is_empty() {
            let _ = fs::create_dir_all(parent);
        }
    }
    let now = unsafe { GetLocalTime() };
    let timestamp = format!(
        "{:04}-{:02}-{:02} {:02}:{:02}:{:02}",
        now.wYear, now.wMonth, now.wDay, now.wHour, now.wMinute, now.wSecond
    );
    if let Ok(mut file) = OpenOptions::new().create(true).append(true).open(&c.log) {
        let _ = writeln!(file, "[{timestamp}] [{level}] {message}");
    }
}

fn lookup(
    d: &Devices,
    role: ERole,
    label: &str,
    errors: &mut Vec<String>,
) -> Option<(String, IMMDevice)> {
    match d.default(role) {
        Ok(device) => Some(device),
        Err(e) if e.code().0 as u32 == 0x80070490 => None,
        Err(e) => {
            errors.push(format!("{label}: {e}"));
            None
        }
    }
}

fn enforce(
    sub: &Subscription,
    target: f32,
    c: &Config,
    saved_mutes: &mut HashMap<String, bool>,
    id: &str,
) -> Result<()> {
    unsafe {
        let current = sub.volume.GetMasterVolumeLevelScalar()?;
        if needs_restore(
            current,
            target,
            f32::from(c.tolerance) / 100.0,
            c.restore_any,
        ) {
            sub.volume.SetMasterVolumeLevelScalar(target, &CONTEXT)?;
        }
        if c.restore_mute {
            let muted = sub.volume.GetMute()?.as_bool();
            let desired = *saved_mutes.entry(id.to_owned()).or_insert(muted);
            if muted != desired {
                sub.volume.SetMute(desired, &CONTEXT)?;
            }
        }
    }
    Ok(())
}

pub fn run(c: &Config) -> Result<()> {
    let Some(_instance) = Instance::acquire()? else {
        return Ok(());
    };
    let _com = Com::init()?;
    let priority = match c.priority.as_str() {
        "high" => HIGH_PRIORITY_CLASS,
        "abovenormal" => ABOVE_NORMAL_PRIORITY_CLASS,
        _ => NORMAL_PRIORITY_CLASS,
    };
    if let Err(e) = unsafe { SetPriorityClass(GetCurrentProcess(), priority) } {
        log(c, "WARN", &format!("Unable to set priority: {e}"));
    }

    let (tx, rx) = mpsc::sync_channel(1);
    let mut devices: Option<Devices> = None;
    let mut subscriptions: HashMap<String, Subscription> = HashMap::new();
    let mut saved_mutes = HashMap::new();
    let mut last_roles = None;
    let mut target = match c.target {
        Target::Percent(p) => Some(f32::from(p) / 100.0),
        Target::Current => None,
    };
    let mut last_error: Option<(String, Instant)> = None;
    let retry = Duration::from_millis(c.retry_ms);
    log(c, "INFO", &format!("Starting native MicVolumeGuard: {c:?}"));

    loop {
        let mut errors = Vec::new();
        if devices.is_none() {
            match Devices::new(&tx) {
                Ok(d) => devices = Some(d),
                Err(e) => errors.push(format!("Device notification registration: {e}")),
            }
        }
        if let Some(d) = &devices {
            let console = lookup(d, eConsole, "Default capture", &mut errors);
            let comm = lookup(d, eCommunications, "Communications capture", &mut errors);
            let roles = (
                console.as_ref().map(|x| x.0.clone()),
                comm.as_ref().map(|x| x.0.clone()),
            );
            if last_roles.as_ref() != Some(&roles) {
                log(c, "INFO", &format!("Capture endpoints changed: {roles:?}"));
                last_roles = Some(roles);
            }
            if target.is_none() {
                if let Some((_, device)) = &console {
                    let result = unsafe {
                        device
                            .Activate::<IAudioEndpointVolume>(CLSCTX_ALL, None)
                            .and_then(|v| v.GetMasterVolumeLevelScalar())
                    };
                    match result {
                        Ok(v) => {
                            target = Some(v);
                            log(c, "INFO", &format!("Captured target: {:.2}%", v * 100.0));
                        }
                        Err(e) => errors.push(format!("Read initial volume: {e}")),
                    }
                }
            }
            let mut seen = HashSet::new();
            for (id, device) in console.into_iter().chain(comm) {
                if !seen.insert(id.clone()) {
                    continue;
                }
                if !subscriptions.contains_key(&id) {
                    match Subscription::new(&device, &tx) {
                        Ok(s) => {
                            subscriptions.insert(id.clone(), s);
                        }
                        Err(e) => {
                            errors.push(format!("Subscribe {id}: {e}"));
                            continue;
                        }
                    }
                }
                if let Some(t) = target {
                    if let Err(e) = enforce(&subscriptions[&id], t, c, &mut saved_mutes, &id) {
                        errors.push(format!("Enforce {id}: {e}"));
                        subscriptions.remove(&id);
                    }
                }
            }
            subscriptions.retain(|id, _| seen.contains(id));
            if seen.is_empty() {
                errors.push("No default capture endpoint available".into());
            }
            if !errors.is_empty() {
                // Recreate the enumerator after audio service interruption or no devices.
                devices = None;
            }
        }

        let timeout = if errors.is_empty() && target.is_some() {
            RECOVERY
        } else {
            retry
        };
        if errors.is_empty() {
            if last_error.take().is_some() {
                log(c, "INFO", "Capture device access recovered.");
            }
        } else {
            let msg = errors.join("; ");
            if last_error
                .as_ref()
                .is_none_or(|(old, at)| old != &msg || at.elapsed() >= Duration::from_secs(300))
            {
                log(c, "WARN", &msg);
                last_error = Some((msg, Instant::now()));
            }
        }
        // No periodic volume polling in the healthy path: wake only on a callback or watchdog.
        let _ = rx.recv_timeout(timeout);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn notifications_coalesce_and_ignore_own_changes() {
        let (tx, rx) = mpsc::sync_channel(1);
        let callback: IAudioEndpointVolumeCallback = VolumeEvents(tx).into();
        let mut data = AUDIO_VOLUME_NOTIFICATION_DATA {
            guidEventContext: CONTEXT,
            ..Default::default()
        };
        unsafe {
            callback.OnNotify(&mut data).unwrap();
        }
        assert!(rx.try_recv().is_err());
        data.guidEventContext = GUID::zeroed();
        unsafe {
            callback.OnNotify(&mut data).unwrap();
            callback.OnNotify(&mut data).unwrap();
        }
        assert!(rx.try_recv().is_ok());
        assert!(rx.try_recv().is_err());
    }

    #[test]
    #[ignore = "Requires a real Windows default microphone; read-only"]
    fn real_endpoint_smoke() {
        let _com = Com::init().unwrap();
        let (tx, _rx) = mpsc::sync_channel(1);
        let devices = Devices::new(&tx).unwrap();
        let mut seen = HashSet::new();
        for role in [eConsole, eCommunications] {
            if let Ok((id, device)) = devices.default(role) {
                if seen.insert(id.clone()) {
                    let sub = Subscription::new(&device, &tx).unwrap();
                    let level = unsafe { sub.volume.GetMasterVolumeLevelScalar().unwrap() };
                    let muted = unsafe { sub.volume.GetMute().unwrap() }.as_bool();
                    assert!((0.0..=1.0).contains(&level));
                    println!("Endpoint {id}: volume={:.1}% muted={muted}", level * 100.0);
                }
            }
        }
        assert!(!seen.is_empty(), "No default capture endpoint available");
    }
}
