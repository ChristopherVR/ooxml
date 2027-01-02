# Members that were deleted from an instance of a master

What Visio 16.0 (build 20625) writes when a member of a group is deleted from an instance of a master.

![Visio 16, the renderer before the fix and after it](removed-members-native.png)

- The instance names the members it has, and marks one that was deleted: `<Shape Del="1" MasterShape="8" .../>`.
- The mark is always in the list of the instance itself, also for a member of an inner group (`glass removed`: the glass was
  in the group `window`). For a whole inner group there is a mark for the group and for each of its members.
- A member that is neither named nor marked comes back when Visio opens the drawing. It gets the next free number as its ID.
  When a shape in the list has that number and no `MasterShape`, it is taken for this member. Drawings saved by Visio have
  such shapes where a member was replaced.

Before, a mark was only looked for in the group the member was in, so members of inner groups were drawn again.

In `removed-members-added-native.vsdx` the glass was deleted, the drawing saved and opened again, and a shape drawn in the
window. Visio gave it the number the glass had had. It has no `MasterShape` either, but the mark says that the glass is
gone, so it is a shape of its own.

Both drawings were made with Visio 16.0 (build 20625) and contain no third-party content. Only output was
measured; no Visio binary was inspected.
