#![cfg_attr(all(windows, not(debug_assertions)), windows_subsystem = "windows")]

use std::path::PathBuf;

#[derive(Debug, PartialEq)]
enum Target {
    Percent(u8),
    Current,
}

#[derive(Debug)]
struct Config {
    target: Target,
    tolerance: u8,
    retry_ms: u64,
    restore_any: bool,
    restore_mute: bool,
    priority: String,
    log: PathBuf,
}

impl Default for Config {
    fn default() -> Self {
        Self {
            target: Target::Percent(100),
            tolerance: 1,
            retry_ms: 1000,
            restore_any: false,
            restore_mute: false,
            priority: "normal".into(),
            log: std::env::var_os("LOCALAPPDATA")
                .map(PathBuf::from)
                .unwrap_or_else(std::env::temp_dir)
                .join("MicVolumeGuard")
                .join("MicVolumeGuard.log"),
        }
    }
}

fn parse(args: impl IntoIterator<Item = String>) -> Result<Option<Config>, String> {
    let mut c = Config::default();
    let mut args = args.into_iter();
    while let Some(arg) = args.next() {
        let key = arg.trim_start_matches('-').to_ascii_lowercase();
        let mut value = || {
            args.next()
                .ok_or_else(|| format!("Missing value for {arg}"))
        };
        let percent = |s: String| {
            s.parse::<u8>()
                .ok()
                .filter(|v| *v <= 100)
                .ok_or_else(|| format!("Expected percentage 0–100, got {s}"))
        };
        match key.as_str() {
            "help" | "h" | "?" => return Ok(None),
            "targetpercent" | "target-percent" => {
                let s = value()?;
                c.target = if s.eq_ignore_ascii_case("current") {
                    Target::Current
                } else {
                    Target::Percent(percent(s)?)
                };
            }
            "tolerancepercent" | "tolerance-percent" => c.tolerance = percent(value()?)?,
            "pollms" | "poll-ms" => {
                c.retry_ms = value()?
                    .parse::<u64>()
                    .ok()
                    .filter(|v| (50..=5000).contains(v))
                    .ok_or("PollMs must be between 50 and 5000")?;
            }
            "restoreanychange" | "restore-any-change" => c.restore_any = true,
            "alsorestoremute" | "also-restore-mute" => c.restore_mute = true,
            "processpriority" | "process-priority" => {
                c.priority = value()?.to_ascii_lowercase();
                if !matches!(c.priority.as_str(), "normal" | "abovenormal" | "high") {
                    return Err("Priority must be Normal, AboveNormal or High".into());
                }
            }
            "logpath" | "log-path" => c.log = value()?.into(),
            "role" => {
                if !matches!(
                    value()?.to_ascii_lowercase().as_str(),
                    "console" | "multimedia" | "communications"
                ) {
                    return Err("Invalid legacy role".into());
                }
            }
            _ => return Err(format!("Unknown argument: {arg}")),
        }
    }
    Ok(Some(c))
}

// Avoid false corrections caused by scalar floating-point rounding at the tolerance boundary.
fn needs_restore(current: f32, target: f32, tolerance: f32, any: bool) -> bool {
    let delta = target - current;
    (if any { delta.abs() } else { delta }) > tolerance + 1e-6
}

#[cfg(windows)]
mod native;

fn main() {
    match parse(std::env::args().skip(1)) {
        Ok(Some(config)) => {
            #[cfg(windows)]
            if let Err(e) = native::run(&config) {
                native::log(&config, "ERROR", &format!("Fatal error: {e}"));
                eprintln!("{e}");
                std::process::exit(1);
            }
            #[cfg(not(windows))]
            {
                let _ = config;
                eprintln!("MicVolumeGuard requires Windows.");
                std::process::exit(1);
            }
        }
        Ok(None) => println!("MicVolumeGuard --target-percent 0..100|current --tolerance-percent 0..100 --restore-any-change --also-restore-mute --poll-ms 50..5000 --process-priority Normal|AboveNormal|High --log-path PATH"),
        Err(e) => {
            #[cfg(windows)]
            native::log(&Config::default(), "ERROR", &e);
            eprintln!("{e}");
            std::process::exit(2);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn args(s: &str) -> impl Iterator<Item = String> + '_ {
        s.split_whitespace().map(str::to_owned)
    }
    #[test]
    fn volume_policy() {
        assert!(needs_restore(0.8, 1.0, 0.01, false));
        assert!(!needs_restore(0.99, 1.0, 0.01, false));
        assert!(!needs_restore(0.9, 0.8, 0.01, false));
        assert!(needs_restore(0.9, 0.8, 0.01, true));
        assert!(!needs_restore(0.5, 0.5, 0.0, true));
    }
    #[test]
    fn legacy_arguments_and_defaults() {
        let c = parse(args("-TargetPercent 72 -Role Multimedia -PollMs 50 -TolerancePercent 2 -RestoreAnyChange -AlsoRestoreMute -ProcessPriority High")).unwrap().unwrap();
        assert_eq!(c.target, Target::Percent(72));
        assert_eq!(c.retry_ms, 50);
        assert_eq!(c.tolerance, 2);
        assert!(c.restore_any && c.restore_mute);
        assert_eq!(c.priority, "high");
        assert_eq!(
            parse(args("")).unwrap().unwrap().target,
            Target::Percent(100)
        );
        assert_eq!(
            parse(args("--target-percent current"))
                .unwrap()
                .unwrap()
                .target,
            Target::Current
        );
    }
    #[test]
    fn invalid_arguments_rejected() {
        for s in [
            "--target-percent 101",
            "--target-percent",
            "--poll-ms 49",
            "--tolerance-percent -1",
            "--unknown",
        ] {
            assert!(parse(args(s)).is_err(), "{s}");
        }
    }
}
