# MicVolumeGuard

A tiny Windows utility that prevents automatic gain control or other applications from changing your preferred microphone volume. The native Rust executable uses Windows Core Audio notifications instead of a continuously running PowerShell process.

## Features

- Watches both the default capture device and default communications capture device, deduplicating shared endpoints.
- Follows default device changes automatically and keeps working if only one of the two roles is available.
- By default, restores volume only when it falls more than the tolerance below the target. Optionally correct changes in either direction or restore each device's original mute state.
- Uses event-driven notifications with a bounded queue, plus a 30-second recovery watchdog and faster retries on errors. The callbacks themselves never block or call Core Audio.
- Runs in the user's interactive session at normal priority by default. The native scheduled task has no execution time limit.
- Logs to %LOCALAPPDATA%\MicVolumeGuard\MicVolumeGuard.log and prevents simultaneous native/legacy instances.

## Install

1. Download the Windows native artifact from the [Native Rust workflow](https://github.com/marcmy/MicVolumeGuard/actions/workflows/native-rust.yml) and extract it to a permanent folder.
2. Run Install.cmd, choose your target volume and whether to start at logon.
3. Use the Start Mic Volume Guard and Stop Mic Volume Guard desktop shortcuts.

The installer prefers MicVolumeGuard.exe if present, stops and replaces the previous scheduled task, and retains the existing task and shortcut names. It requires elevation for task registration; the native guard itself does not run elevated. The old PowerShell script remains available for source checkouts or rollback. Run Uninstall.cmd from the installed folder to remove the task and shortcuts.

## Run directly

    .\MicVolumeGuard.exe --target-percent 85 --tolerance-percent 1

Options:

| Argument | Default | Behavior |
| --- | --- | --- |
| --target-percent 0..100 or current | 100 | Explicit target or capture the initial normal default volume |
| --tolerance-percent 0..100 | 1 | Allowed deviation in percentage points |
| --restore-any-change | Off | Restore increases as well as decreases |
| --also-restore-mute | Off | Restore the original mute state of each endpoint |
| --poll-ms 50..5000 | 1000 | Retry interval after audio access errors (healthy watchdog is fixed at 30 seconds) |
| --process-priority Normal, AboveNormal, High | Normal | Optional process priority |
| --log-path PATH | LocalAppData log | Override the log file; an empty path disables logging |

Legacy PowerShell-style parameter names are accepted, including the ignored Role option. The release executable is windowless; use the log file for runtime diagnostics. Debug builds retain a console.

## Build and test

Install the stable Rust MSVC toolchain and Visual Studio C++ build tools, then:

    cargo test --locked
    cargo build --release --locked

Copy target\release\MicVolumeGuard.exe beside Install.cmd to install from source. The Windows CI packages the binary with the installation scripts and icon. The read-only integration smoke test is opt-in on a PC with a default microphone:

    cargo test --locked real_endpoint_smoke -- --ignored --nocapture

The smoke test reads volume/mute state and registers/unregisters callbacks; it does not set volume or mute.

## Legacy implementation

MicVolumeGuard.ps1 is retained for rollback and comparison. The installer falls back to it if the native executable is absent. The PowerShell installer and uninstaller run only on demand, not as part of normal native guard operation.