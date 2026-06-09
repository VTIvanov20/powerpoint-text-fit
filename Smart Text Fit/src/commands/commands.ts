import { fitSelectedShapes } from "../core/fitSelection";
import { describeError } from "../core/errors";

async function executeFit(
  mode: "width" | "height" | "both",
  event: Office.AddinCommands.Event
): Promise<void> {
  try {
    await fitSelectedShapes(mode);
  } catch (error) {
    console.error(describeError(error));
  } finally {
    event.completed();
  }
}

function fitWidthCommand(
  event: Office.AddinCommands.Event
): void {
  void executeFit("width", event);
}

function fitHeightCommand(
  event: Office.AddinCommands.Event
): void {
  void executeFit("height", event);
}

function fitBothCommand(
  event: Office.AddinCommands.Event
): void {
  void executeFit("both", event);
}

Office.actions.associate("fitWidthCommand", fitWidthCommand);
Office.actions.associate("fitHeightCommand", fitHeightCommand);
Office.actions.associate("fitBothCommand", fitBothCommand);