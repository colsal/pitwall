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

## Our energy

- Energy is % of tank, from green laps only (yellow laps would drag the average down).
- Burn: your override, else the average of the last N green laps (**Laps to average**, 4 by
  default), else your starting estimate. The note under the bar says which one is in use. Pace
  works the same way.

## Pit window

- One line: the laps we can stop in without adding a stop to the finish ("Laps 52–74 · opens
  in 6 laps"), "Open now · pit by lap 74" (green) once we're inside it, or "No stop needed to the
  finish". 52 is the first lap where the remaining full tanks still reach the flag; 74 is the
  last lap this tank reaches.
- If we pit now: the fill to the finish (or a full tank) in % and in MJ, the number the fuel rig
  takes, and the fuel time at the refuel rate.
- **Time lost** = the drive-through loss (typed: pit lane plus slowing in and speeding out,
  green or yellow by the flag) + the fuel time.
- **Burn/lap under yellow**: HH's yellow average for our car, else the average of our own
  yellow laps; until a yellow lap is seen, 35% of the green burn.

## What if we save?

- **Save** is how much further the energy goes: +10% means 10% more laps from the same energy,
  so the per-lap burn is burn ÷ 1.10. Negative rows are using more.
- The green row is the smallest save that drops a stop.
- Time adds your lap-time cost of saving, if you type one in Your inputs.

## If a yellow came out now / This yellow

Under green: what happens if a yellow came out now and lasted 1–6 laps. Under a yellow: the
same for this one. Each row: green laps left once it ends, the lap we'd have to pit by, and the
run time, burning the yellow rate meanwhile.

## Rivals in class

- One row per class place, our car included (bold on a pale band). Each car's own green burn
  and pace; until a car has green laps of its own, it uses ours.
- **Pit by** is the lap it must stop by; the bracket is the same if it burns 15% more or less
  (the "Rival burn range" input).
- **Runs** is how long it can still run.
- **Save for +1 lap** is how much that car would have to save to stay out one more lap. Orange
  at 3% or less: it can easily stop a lap later than its pit-by lap says.
- **Strip**, one box per lap from now, key on the heading line: grey = stopping then adds a
  stop, green = window open, amber = its last 3 laps, red = out of energy, white = the race is
  over.

## Your inputs and car and track

Light-blue boxes are the only cells to type in. Tank energy and refuel rate are the season's
BoP numbers; the drive-through losses are per track. The car and track values will come from
the track book later.
