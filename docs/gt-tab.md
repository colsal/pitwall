# Reading the GT tab

The sheet itself carries almost no explanation, on purpose: the strategist knows the race. This
page is the detail behind each block, for anyone who wants it.

Every number here is an **energy limit**: the most laps a tank allows, the fewest stops
energy forces, the window in which that minimum is still possible. Tires, driver times, an
undercut or track position can make an earlier or extra stop the right call; that's the
strategist's decision on top of these limits, not something the sheet claims to know.

## Top

- **Status** (LIVE / STALE / OFFLINE) and how many seconds ago the feed last updated. Live cells
  go blank when the feed is down; typed values always win over live ones.
- **Tiles:** time left, flag, laps to go, min stops, class position, lap.
  Laps to go = time left ÷ our green pace, rounded up. The flag falls when the overall leader
  crosses after time expires and we finish on our next crossing, so it can be one lap out.
  **Min stops** = the fewest stops energy allows from here: ⌈(laps to go − range) ÷ full-tank
  range⌉.
- **Yellow line under the tiles** appears only when the sheet can't work things out: no green
  lap yet (a start under yellow, for example), so there's no burn or pace to go on. Type a
  starting burn/lap and green pace in **Your inputs** and the sheet fills in at once; the first
  green laps replace them.

## Energy

- Energy is % of tank, from green laps only (yellow laps would drag the average down).
- **Range**: laps left on this tank before it's empty (less any reserve), the lap that is, and
  the time at green pace.
- Burn: your override, else the average of the last N green laps (**Laps to average**, 4 by
  default), else your starting estimate. The note says which: "4-lap green average", "Burn
  estimated", "Burn overridden" (and "pace estimated" until a green lap gives a pace).
- **Full-tank range**: laps a full tank lasts at this burn.

## Min-stop window

- One line: the laps in which we can stop and still finish on the minimum number of stops
  ("Laps 52–74 · opens in 6 laps"), "Open now · last lap 74" (green) once we're inside it, or
  "Finishes on this tank". 52 is the first lap from which the remaining full tanks still reach
  the flag; 74 is the last lap this tank reaches. Stopping earlier is possible; it costs an
  extra stop on energy alone.
- **Fuel to add now**: what a stop this lap needs to reach the finish (or a full tank), in % and
  in MJ, the number the fuel rig takes; **fuel time** at the refuel rate.
- **Time lost** = the drive-through loss (pit lane plus slowing in and speeding out, green or
  yellow by the flag) + the fuel time. The drive-through is the typed value; blank, it is
  our own measured median (`PW.PitLoss`), then the class's.
- **Box now**: the class position we would rejoin in if we stopped this lap, at the Strategy
  tab's stop cost (see [strategy-tools.md](strategy-tools.md)).
- **Burn/lap under FCY**: HH's yellow average for our car, else the average of our own yellow
  laps; until a yellow lap is seen, 35% of the green burn.

## Energy change

- **Energy Δ** is the change in energy per lap: −10% means 10% less per lap (a save), +10% means
  10% more. Per lap, laps on this tank, the max lap, the time and the min stops for each.
- The green row is the smallest save that drops a stop.
- Time adds your lap-time cost of saving, if you type one in Your inputs.

## FCY

Under green, **If FCY now**: what happens if a full-course yellow came out now and lasted 1–6
laps. Under a yellow, **FCY in progress**: the same for this one. Each row: green laps left once
it ends, the max lap, and the run time, burning the FCY rate meanwhile.

## Rivals in class

- One row per class place, our car included (bold on a pale band). Each car's own green burn
  and pace; until a car has green laps of its own, it uses ours.
- **Max lap** is the last lap its energy reaches; the bracket is the same if it burns 15% more
  or less (the "Rival burn range" input).
- **Runs** is how long it can still run.
- **+1 lap at Δ**: the energy-per-lap change that buys that car one more lap ("−3%": it can stay
  out a lap longer by using 3% less a lap). Orange at 3% or less.
- **Strip**, one box per lap from now, key on the heading line: before window (stopping then
  costs it an extra stop), in window, final 3 laps (of its energy), out of energy; white = the
  race is over.

## Your inputs and car and track

Light-blue boxes are the only cells to type in. Tank energy and refuel rate are the season's
BoP numbers; the drive-through losses are per track. The car and track values will come from
the track book later.
