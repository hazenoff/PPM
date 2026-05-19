# Paladin Performance Maximizer (PPM) v7
### Paladin Business Consulting | Windows 10/11 Performance Optimization Tool

---

## Overview

PPM is a single-file PowerShell/WPF tool that applies a layered set of Windows performance optimizations. It runs on Windows 10/11, requires administrator privileges, and is designed to be surgical — it touches only what it needs to, backs up what it changes, and provides full restore capability.

**Requirements**
- Windows 10 or 11 (64-bit)
- PowerShell 5.1 (built into Windows — no install needed)
- Administrator rights
- .NET Framework 4.x (present on all Win 10/11 machines)

**How to run**
```
Right-click Paladin-PPM-v7.ps1 → Run with PowerShell
```
PPM will auto-elevate to admin if needed. On first run it may ask to bypass execution policy — that's normal for unsigned scripts.

---

## Tabs

### Master Optimizer
The main event. One-click system-wide tuning across three tiers:

| Tier | What it does | Safe to leave on? |
|------|-------------|-------------------|
| **Safe** | Power plan, visual effects, service hardening, network stack tuning, startup cleanup | Yes — always apply |
| **Advanced** | CPU scheduler, MMCSS, HAGS, timer resolution, adapter power | Yes for gaming/workstation use |
| **Experimental** | Core parking, C-state control, pagefile adjustments, DisablePagingExecutive | Test before leaving on |

**Run Continuously** re-applies standby list cleanup and registry flushes on a timer (default: 20s/40s). Useful for memory-intensive workloads. Not needed for most users — the one-time apply already persists across reboots.

---

### Overview
Live system snapshot: RAM usage, power plan, disk mode, CPU info, current optimization state.

---

### Optimizations
Itemized view of every tweak the Master Optimizer applies. Shows current state vs. optimized state. Read-only — use Master Optimizer to apply.

---

### Restore
Full rollback. Reverts every registry key, service setting, and power configuration that PPM changed. Works even after reboot because changes are backed up to `HKLM\SOFTWARE\Paladin\PPM\Backup`.

---

### Low RAM Boost *(legacy)*
Quick working-set trim for machines under severe memory pressure. Frees physically-backed memory by asking Windows to evict process working sets. Instant, safe, reversible (Windows will re-page as needed).

---

### Anti-AI *(Opt-In)*
Disables Windows AI features: Copilot, Recall, Windows Intelligence Platform, AI-assisted search. Registry-level — survives reboots. Restore tab reverts all of it.

---

### Disk Guard *(Opt-In)*
Prevents Windows from downgrading NVMe/SSD drives to DRAM-less compatibility mode. Also configures write caching policy. Useful on systems that auto-detect drives incorrectly.

---

### AV Throttle *(Opt-In)*
Installs a scheduled task that temporarily suspends Windows Defender's real-time scanning priority during CPU-intensive work sessions (gaming, rendering, compilation). Does not disable Defender — only throttles its scheduling priority. Restores automatically when the session ends.

---

### Perf Experiments *(Opt-In)*
Advanced one-shot tweaks that fall outside the Safe/Advanced tiers:

- **CPU Scheduler**: Win32PrioritySeparation short-quanta + high foreground boost
- **MMCSS SystemResponsiveness**: reduces background allocation from 20% to 10%
- **DisablePagingExecutive**: keeps kernel code pinned in physical RAM
- **GlobalTimerResolutionRequests**: honors 0.5ms timer requests from apps
- **SecondLevelDataCache**: sets L2 cache hint from actual CPU topology
- **AMD fTPM diagnostic**: detects fTPM stutter risk (read-only, no changes)

---

### RAM Disk *(Opt-In)*
Creates a RAM-backed virtual drive using ImDisk. PPM will install ImDisk if not present. The RAM disk is mounted at boot via a scheduled task and unmounted on shutdown. Useful for temp files, browser cache, or staging builds.

---

### RAM Boost
Working-set management:

- **Push to RAM**: loads a chosen executable into physical RAM and locks it (prevents paging). Good for apps you want to stay fast after the first launch.
- **Remove from RAM**: releases the lock.
- **Warm App Cache**: pre-loads a list of apps into the file system cache so their first launch is fast.

Also available from the system tray icon.

---

### Benchmark
Before/after comparison: measures RAM bandwidth, disk sequential read, and a CPU integer loop. Run before applying optimizations, apply, then run again to see the delta.

---

### RAM Optimizer
Manual, per-session memory management. Not something Master Optimizer touches — this is surgical.

**Standby List**
Windows keeps evicted pages in a "standby" list in case they're needed again. This is normally good — but when RAM is full, it slows things down. These buttons flush it:

| Button | What it does |
|--------|-------------|
| **Smart Clean** | Cleans standby + working sets + modified pages. Full flush. |
| **Working Sets** | Trims each process's physically-backed pages. |
| **Flush Modified** | Writes modified (dirty) pages to disk, frees RAM. |
| **Empty Standby** | Empties the standby list only. |
| **Priority 0 Standby** | Removes only lowest-priority standby pages. |
| **Auto-Clean** | Enables a 5-minute timer that runs Smart Clean when free RAM drops below the threshold you set. |

**Warm Cache**: same function as the RAM Boost tab — maintain a list of apps to pre-warm.

---

### File Cache
Controls Windows' file system cache (SuperFetch/SysMain). On systems with lots of RAM, Windows uses spare memory to cache frequently-used files. PPM lets you tune how aggressively it does this.

- **L1 RAM size**: how much RAM Windows uses for file caching (1–16 GB)
- **L2 SSD path**: optional second-tier cache on a fast SSD
- **SysMain mode**: Auto (Windows decides) / Force On / Force Off
- **Disk list**: shows all physical drives — select one to use as L2

---

### System Boost *(Opt-In)*
One-shot system-level changes. Each has an Enable and a Restore button.

| Setting | What it does |
|---------|-------------|
| **VBS Disable** | Disables Virtualization-Based Security. Frees ~5-15% CPU overhead on some systems. Requires reboot. |
| **HPET Disable** | Disables High Precision Event Timer. On most modern systems, TSC is faster. |
| **Hibernate Disable** | Removes hiberfil.sys. Frees disk space equal to your RAM. |
| **Pagefile Optimize** | Sets pagefile to a fixed size (avoids fragmentation from dynamic resizing). |
| **MemCompression Disable** | Stops Windows from compressing RAM pages. Reduces CPU load on RAM-constrained machines. |
| **HAGS Enable** | Hardware-Accelerated GPU Scheduling. Reduces GPU latency on supported hardware. |
| **SSD Trim** | Runs a manual Trim pass on all SSDs immediately. |

---

### Process Optimizer
Per-process priority, affinity, and I/O tuning. The surgical layer. Master Optimizer does not touch these — they're intentionally per-session.

| Control | What it does |
|---------|-------------|
| **Priority** | Sets CPU scheduling priority (Idle / BelowNormal / Normal / AboveNormal / High / Realtime) |
| **Background I/O** | Tells Windows to deprioritize this process's disk I/O |
| **Normal I/O** | Restores normal I/O priority |
| **Memory Priority** | Sets how aggressively Windows pages this process |
| **Affinity** | Pins the process to specific CPU cores (hex mask) |
| **Guardian** | Continuously re-applies priority settings — useful for processes that reset themselves |
| **Auto-Refresh** | Refreshes the process list every 5 seconds |

---

### Log
Full session log with timestamps. View Log button opens it in Notepad for searching/saving.

---

## System Tray

After running, PPM places an icon in the system tray. Right-click it:

- **Option A — Lock in RAM**: locks a running process's working set in physical RAM
- **Option B — Push to RAM Disk**: moves a file to the RAM disk (if enabled)
- **Warm App Cache**: pre-loads app list into file cache
- **Process Manager**: lightweight process viewer with priority controls
- **Tor Browser**: install/open/configure Tor (if enabled)

---

## What PPM Does NOT Touch

- Microsoft 365 / Teams / Office services
- Windows Search indexer (unless you explicitly enable it in Perf Experiments)
- SysMain (SuperFetch) — only the File Cache tab changes this, opt-in
- Any setting not explicitly listed in the Optimizations tab

---

## Restore / Uninstall

**Restore all settings**: Restore tab → click Restore All. Reboots may be needed for VBS/pagefile changes.

**Remove PPM completely**:
1. Restore tab → Restore All
2. Delete `C:\ProgramData\Paladin\` folder
3. Remove the scheduled tasks (if AV Throttle / RAM Disk were enabled): Task Scheduler → Paladin folder
4. Delete the shortcut PPM created (if any)

PPM does not install anything in Program Files or modify the registry outside of `HKLM\SOFTWARE\Paladin` and the optimization keys it tunes.

---

## FAQ

**Does it need an internet connection?**
No. Completely offline. The only network activity is if you use the Tor Browser feature.

**Is it safe on a work machine?**
Use the Safe tier only, skip Opt-In tabs, and don't use Anti-AI or System Boost. The Safe tier is designed to not touch anything that would affect domain membership, VPN, or Office 365.

**My game stuttered after applying — what do I do?**
Restore tab. If it was VBS Disable or HPET Disable (System Boost), those sometimes behave differently per-game. Apply one at a time and test.

**What's the difference between RAM Optimizer and Low RAM Boost?**
Low RAM Boost is the old, simple version — one button, flushes everything. RAM Optimizer is the full version with surgical controls and auto-clean. Use RAM Optimizer.

**Does the Run Continuously mode wear out my SSD?**
The continuous cycle doesn't write to disk — it trims the in-memory standby list and flushes registry buffers. No additional SSD writes.

---

*PPM v7 | Paladin Business Consulting | Build 2026-05-19*
