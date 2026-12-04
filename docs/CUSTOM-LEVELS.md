# RD1 custom levels and editor

Status: **v2**. Original levels are never modified; custom levels are separate
`RCL` files written under `data\rd1\custom\`. v2 adds up to 16 rooms with
left/right exits, per-room tile pages, a start room and a music track; v1
files still load.

## Launching

- Launcher → **Level editor**
- or `RickVB6.exe -editor [FILE]`
- default file: `data\rd1\custom\custom.rcl`

`-customlevel FILE` starts a custom level directly, without the launcher/title:

```
RickVB6.exe -customlevel data\rd1\custom\custom.rcl
```

## Editor controls

The editor opens the original map 1 submap as a read-only starting template.
The first template room is a single room; add more with **I**.

| Input | Action |
|---|---|
| Left click map | paint selected tile / add mark / set start |
| Right click map | erase tile / remove mark |
| Left/right drag | paint continuously |
| Click tile palette | select tile |
| Click entity palette | select entity (entity mode) |
| TAB | tile ↔ entity palette |
| T / M / G / C | tile / entity / set-start / connection mode |
| N / B | next / previous room |
| I / K | insert a copy of this room / delete this room |
| `[` `]` | connection mode: previous / next target room |
| F / U | flood fill with the selected tile / undo the last edit |
| F7 / F8 | music track −/+ (0..28) |
| F9 / F10 | entity mode: cycle the mark's flags / latency (0..7) |
| F2 | save `RCL2` |
| F3 | load `RCL2` |
| F4 | new blank level (one room) |
| F5 | save + launch playtest |
| F6 | copy the original map-1 template into this room (keeps links) |
| W / X | tile palette page |
| P | map tile bank/page 0↔1 (current room) |
| arrows / PageUp / PageDown | cursor / scroll |
| Space / Del | paint / erase at cursor |
| ESC | exit editor |

Marks: yellow squares are entities, the green square is the player start and
only appears in the start room. In entity mode, F9 cycles the mark's flag bit
(`0,1,2,4,8,10,20,40,80`) and F10 cycles latency `0..7`; the status line shows
both for the mark under the cursor. Room links are drawn as coloured bars on the
left/right edge; the colour tells you which room the exit leads to. The link
palette (connection mode) shows one colour block per room, plus the current
room's exits.

## Connection mode

Press **C**, choose a target room with `[` / `]` (or click its colour block),
then left-click the left or right edge band of the map. The side you click
becomes an exit to the target room. Right-click that side to remove the exit.
One exit per side is enough for normal rooms; the format allows up to 15 per
room.

Rooms are entered at the opposite edge, at the same height and scroll row:
editor links use `rowout = rowin = 63`, which matches any exit height and
leaves the camera row unchanged. This is the simplest predictable behaviour
when all rooms share the same 44-row grid. Add the reciprocal link on the
other room if the player should be able to walk back.

## v2 format (`RCL1` magic, version 2)

Little-endian binary.

```
0   char[4]  "RCL1"
4   u16      version = 2
6   u16      room count (1..16)
8   u16      start x (pixels)
10  u16      start y (pixels)
12  u16      start camera row (0..19)
14  u16      start room
16  u8       music track (play_music D1=0)
17  u8[7]    reserved

24  room record(s):
    u8       page (0/1, tile bank)
    u8       start row
    u8[2]    reserved
    u8[1408] tiles, 32 columns x 44 rows, row-major
    u16      mark count
    u8[5]    marks: row, ent, flags, xy, lt
    u16      connection count
    u8[4]    connections: dir, rowout, submap, rowin
```

Tile grid: 32×44 tiles of 8×8 pixels. Marks use the engine encoding:

- `row = tileY & 0xF8`
- `xy = ((tileX * 8) & 0xF8) | (tileY & 7)`
- `flags`/`lt` are the reference mark fields (the editor writes 0; they can be
  edited with a hex tool for now).

Connections: `dir` is 0 = right, 1 = left; `submap` is the target room index.
The loader appends a `dir = &HFF` sentinel to every room's list, and a
`row = &HFF` sentinel to every room's marks, matching the original tables.
`submap = &HFF` in a connection ends the map (the engine then advances to the
next original map); the editor does not create those.

The custom loader fills `gMapMaps(0)`, `gMapSubmaps`, `gMapMarks` and
`gMapConnect`, then `RD1MapInit` copies the active room's tile grid instead of
expanding `map_blocks`/`map_bnums`. Assets, entity tables and tile flags
remain the original read-only data. A v1 file (per-room fields `connect dir`,
`rowout`, `next submap`, `rowin`, then marks) is still accepted.

## Limits

- 16 rooms; 15 connections per room; 152 connections in total.
- 255 marks per room; 522 marks in total (including sentinels).
- The editor exposes tiles, entities, start, room links, tile page, music and
  entity flags/latency. Rectangle copy is not in the UI yet; fill and a
  one-level undo are.
- ST artwork only in the editor; the level itself also runs with PC art.
- A blank room is empty: paint solid tiles (values `0xBE..0xFB` are solid) and
  a floor before playtesting.