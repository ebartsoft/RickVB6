# RickVB6

A pure **Visual Basic 6** reimplementation of **Rick Dangerous** and
**Rick Dangerous II**, written against the original Atari ST and IBM PC
behaviour.

The game runs on the VB6 runtime and Win32 APIs only. There are no OCX
controls, no third-party libraries, no pre-rendered audio, and no emulator
shortcut for the game logic. The result is a native Windows build with the
original 25 Hz / 50 Hz cadence, ST artwork by default, optional PC artwork and
behaviour, bit-exact ST sound, and an in-game level editor.<br/>
![Rick Dangerous](docs/m2-play.png)

## Highlights

- **Rick Dangerous I** - all four maps, title/attract, hall of fame, map
  intro, pause, game over, name entry, demo playback and full map/submap
  transitions.
- **Rick Dangerous II** - maps 1-4, title/attract, level picker, scene
  animations, game over/name entry, double-buffered screens and slide
  transitions.
- **ST and PC presentation** - ST 32-colour artwork by default, PC CGA
  artwork and PC behaviour selectable at launch.
- **Bit-exact audio** - the original ST sound engines run under a pure-VB6
  68000 + YM2149 + MFP emulation. All 29 RD1 tracks and 86 RD2 audio
  scenarios render byte-identically to the reference.
- **Custom levels** - a multi-room editor with tile/entity/start editing,
  exits, flags/latency, fill/undo and music selection.
- **Verified against xrick** - state, framebuffer, level images and audio are
  compared byte-for-byte with the C reference.

## Screenshots

| Rick Dangerous | Rick Dangerous II |
|---|---|
| ![RD1 play](docs/m2-play.png) | ![RD2 play](docs/rd2-play.png) |

| PC artwork | Level editor |
|---|---|
| ![PC play](docs/pc-play.png) | ![Editor](docs/editor.png) |

## Requirements

- Windows.
- Visual Basic 6.0 IDE (`VB6.EXE`) to build the project. Native-code
  compilation requires the Professional or Enterprise edition.
- The Microsoft VB6 runtime (`MSVBVM60.DLL`) to run the executable. It is
  normally already present on Windows systems;

## Run

```text
RickVB6.exe
```

Open the launcher, choose the game and artwork, then start. The launcher stores
the selection in `RickVB6.ini`; it does not start a game by itself. Use the
`-game 1` or `-game 2` switches (or the included shortcuts) to bypass the
launcher.

Common command lines:

```text
RickVB6.exe -game 1 -play
RickVB6.exe -game 1 -title
RickVB6.exe -game 1 -play -map 3
RickVB6.exe -game 2 -play
RickVB6.exe -game 2 -fullscreen
RickVB6.exe -game 1 -art pc -play
RickVB6.exe -customlevel LEVEL.rcl
RickVB6.exe -editor [LEVEL.rcl]
```

Useful switches include:

```text
-game 1|2       select the game
-art st|pc      select artwork (behaviour follows unless -behaviour is given)
-behaviour st|pc
-play           start play immediately
-title          full title/attract flow
-demo           play the embedded demo
-map N          select an RD1 map entry or RD2 map
-submap N       select an RD1 submap
-windowed / -fullscreen
-zoom N / -client WxH
-frames N       stop after N frames (automation)
-shot FILE      save a 32bpp BMP screenshot
-dumpfb FILE    save the raw 320x200 indexed framebuffer
-dumpmap FILE   save the expanded map and tile flags
-trace FILE / -ctrltrace FILE
-pause
-lives N / -score N
-fast           deterministic headless logic, no pacing/painting
-nosound
-customlevel FILE
-editor [FILE]
-rd2selftest / -rd2dump FILE
```

## Controls

| Input | Action |
|---|---|
| Arrow keys | move, climb, aim |
| Ctrl or Space | fire |
| P | pause/resume |
| Esc | quit RD1, or return to the RD2 title |
| F1 | fullscreen |
| F2 / F3 | zoom out / in |
| F4 | mute |
| F5 / F6 | volume down / up |
| F12 | screenshot |

## Custom levels and editor

The editor is available from the launcher or with `-editor`. It edits a
separate `RCL` file and never modifies the original levels or assets.

Features:

- 32x44 tile room, tiles and entity marks.
- Up to 16 linked rooms with left/right exits.
- Start position, start room and per-room tile page.
- Entity flag and latency editing.
- Flood fill and one-level undo.
- Music track selection.
- Original template copy per room.
- Playtest with `-customlevel`.

See `docs/CUSTOM-LEVELS.md` for the format and full control reference.

## Data and provenance

The ported logic is derived from
[xrick](https://github.com/zpqrtbnk/xrick), the open-source Rick Dangerous
engine, and keeps the upstream MIT terms for the code.

Rick Dangerous and Rick Dangerous II were created by Simon Phipps and published
by Core Design / MicroProse. Ownership of the original game assets is unclear;
the data is included for the same fan/educational purpose as xrick. It is not
claimed as original work and must not be sold or presented as an official
release.

This is a fan/educational project and is not affiliated with or endorsed by the
Rick Dangerous rights holders.

## License

The RickVB6 **source code** is released under the MIT License. See `LICENSE`.

The MIT license does **not** cover the Rick Dangerous game data, artwork,
sound or screenshots in `data/`, `data.pak` or `docs/*.png`; those are excluded
and remain the property of their respective owners.

The ported code is derived from xrick, copyright (C) 1998-NOW BigOrno, and
retains the upstream MIT notice. The original game assets were created by
Simon Phipps and published by Core Design / MicroProse; their ownership is
unclear. This is a fan/educational project, not an official release, and is not
affiliated with or endorsed by the rights holders.

## Credits

RickVB6
by EBArtSoft@  
Created with Microsoft Visual Basic 6  
AI assistance: OpenCode + DeepSeek V4.1 Flash 1017

## Source Credits

- Stéphane Gay (that's his name) / [ZpqrtBnk](https://github.com/zpqrtbnk) and the xrick contributors for the reference engine.
- Simon Phipps and the original Rick Dangerous team for the games.
<br/>

> [!IMPORTANT]
> Distributed VB6 executables may appear as viruses; simply let your antivirus software remove them and compile the project you need from Visual Studio. Never trust a .EXE from unknown source.
<br/>

> [!CAUTION]
> This project is a port of an existing project, which itself was derived from a commercial production. As such, it cannot be sold, and no profit may be generated from it.
<br/>

> [!NOTE]
> This is a fan/educational project, not an official release, and is not affiliated with or endorsed by the rights holders. Enjoy.
<br/>
