# GIS Mapping Assistant

A small Windows helper I built during a campus GIS internship to reduce repetitive data entry while keeping mapping decisions with the operator.

## Try it on Windows

Open the [Windows build](windows/GIS%20Mapping%20Assistant.exe) with the [fictional workbook](examples/Fictional%20Door%20Inventory.xlsx). See the [quick-start guide](QUICKSTART.md) and [verification notes](VERIFICATION.txt). The portfolio build uses a separate local settings folder; it does not place doors in GIS.

## The problem

To map one inventory record, I had to find the right spreadsheet row, copy the door ID, locate the opening on the floor plan, and record my progress. The copying and tracking were repetitive; identifying the right opening wasn't. Door IDs could repeat, and a spreadsheet description didn't always match the map.

## What I changed

The helper brings the next record's floor, location, and door ID together and copies the ID to the clipboard. After checking the actual opening in GIS, I can mark the record as mapped. I can also skip an uncertain record and leave a reason in the helper's review queue.

I chose to automate the handoff between the inventory and GIS, not the map placement. A plausible match isn't enough evidence to place a point. When an ID repeats, floor and location can help distinguish the records, but the operator still verifies the physical opening.

## A fictional walkthrough

| Inventory record | What the helper does | What I decide |
| --- | --- | --- |
| CL-101, first floor, south lobby | Copies the ID and keeps the row ready | Confirm the opening, then mark it mapped |
| CL-210 appears on two floors | Shows floor and location with each record | Match the right row to the right opening |
| CL-102 and CL-103 both say “west corridor” | Keeps them separate and lets me flag them for review | Leave them unmapped until I can tell which is which |

## How I checked it

- Tested repeated IDs on different rows so a status change wouldn't mark the wrong record.
- Fixed a save issue where the helper could reopen its own workbook but Excel could not. In the packaged build’s [verification run](VERIFICATION.txt), desktop Excel reopened all four test saves, and each save changed only the intended status.
- Kept ambiguous records unmapped for review rather than forcing a match.

## What this improved

I used the helper in the internship to reduce manual copying and progress tracking. That left more attention for the work that actually needed judgment: reconciling the inventory with the floor plan. I didn't collect a formal before-and-after timing benchmark.

This case study does not include live inventory, campus floor plans, or internal systems.
