import { Color, Icon } from "@raycast/api";

export const STATES = [
  {
    arg: "available",
    wire: "Available",
    title: "Available",
    icon: Icon.CheckCircle,
    color: Color.Green,
  },
  { arg: "busy", wire: "Busy", title: "Busy", icon: Icon.CircleFilled, color: Color.Red },
  {
    arg: "dnd",
    wire: "DoNotDisturb",
    title: "Do Not Disturb",
    icon: Icon.MinusCircle,
    color: Color.Red,
  },
  {
    arg: "brb",
    wire: "BeRightBack",
    title: "Be Right Back",
    icon: Icon.Clock,
    color: Color.Yellow,
  },
  { arg: "away", wire: "Away", title: "Appear Away", icon: Icon.Clock, color: Color.Yellow },
  {
    arg: "offline",
    wire: "Offline",
    title: "Appear Offline",
    icon: Icon.XMarkCircle,
    color: Color.SecondaryText,
  },
];

/** Also takes what only Teams sets, such as "BusyIdle" and "PresenceUnknown". */
export function presenceIcon(availability?: string) {
  const state = STATES.find((s) => s.wire === availability?.replace(/Idle$/, ""));
  return state
    ? { source: state.icon, tintColor: state.color }
    : { source: Icon.Person, tintColor: Color.SecondaryText };
}
