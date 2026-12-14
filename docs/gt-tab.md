# Reading the GT tab

The sheet itself carries almost no explanation, on purpose: the strategist knows the race. This
page is the detail behind each block, for anyone who wants it.

## Top

- **Status** (LIVE / STALE / OFFLINE) and how many seconds ago the feed last updated. Live cells
  go blank when the feed is down; typed values always win over live ones.
- **Tiles:** time left, flag, laps to go, stops to finish, class position, lap.
  Laps to go = time left ÷ our green pace, rounded up. The flag falls when the overall leader
  crosses after time expires and we finish on our next crossing, so it can be one lap out.
- **Yellow line under the tiles** appears only when the sheet can't work things out: no green
  lap yet (a start under yellow, for example), so there's no burn or pace to go on. Type a
  starting burn/lap and green pace in **Your inputs** and the sheet fills in at once; the first
  green laps replace them.

## Our energy and If we pit this lap

- Energy is % of tank, from green laps only (yellow laps would drag the average down).
- Burn: your override, else the average of the last 4 green laps, else your starting estimate.
  The note under the bar says which one is in use.
- Window opens = the first lap where stopping adds no stop to the finish.
- Fill is to the finish (or a full tank), in % and in MJ, the number the fuel rig takes.
- Tires add = tire change time beyond the fuel time (they run in parallel).

## What if we save?

- **Save** is how much further the energy goes: +10% means 10% more laps from the same energy,
  so the per-lap burn is burn ÷ 1.10. Negative rows are using more.
- The line on top, and the green row, name the smallest save that drops a stop.
- Time adds your lap-time cost of saving, if you type one in Your inputs.

## If the yellow ends in…

Green laps left, pit-by lap and run time if the yellow lasts 1–6 more laps, burning the
"Yellow burn vs green" share of a green lap meanwhile.

## Rivals in class

- One row for us and one per class position. Each car's own green burn and pace; until a car
  has green laps of its own, it uses ours.
- **Pit by** is the lap it must stop by; the bracket is the same if it burns 15% more or less
  (the "Rival burn range" input).
- **Runs** is how long it can still run.
- **Stretch 1 lap** is the save that buys that car one more lap before it must stop. It shows
  when it's inside the range, and turns orange when it's small (≤ the input, 3%): that car can
  easily stay out a lap longer than its pit-by lap says.
- **Strip**, one box per lap from now: grey = too early (stopping adds a stop), green = window
  open, amber = its last 3 laps, red = out of energy, white = the race is over.

## Your inputs and car and track

Light-blue boxes are the only cells to type in. The car and track values (BoP pre-filled with
the 2026 Rolex numbers) will come from the track book later.
