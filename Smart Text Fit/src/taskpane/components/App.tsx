import * as React from "react";
import {
  Button,
  Text,
  Title2,
} from "@fluentui/react-components";

function getErrorMessage(error: unknown): string {
  if (
    typeof OfficeExtension !== "undefined" &&
    error instanceof OfficeExtension.Error
  ) {
    return `${error.code}: ${error.message}\n${JSON.stringify(
      error.debugInfo,
      null,
      2
    )}`;
  }

  if (error instanceof Error) {
    return error.message;
  }

  return String(error);
}

const App: React.FC = () => {
  const [message, setMessage] = React.useState("Ready");

  const inspectSelection = async (): Promise<void> => {
    setMessage("Reading selection…");

    try {
      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();

        shapes.load("items/id,items/name,items/type");
        await context.sync();

        console.log("Selection:", shapes.items);

        if (shapes.items.length === 0) {
          setMessage(
            "No shape detected. Select the text-box border."
          );
          return;
        }

        setMessage(
          shapes.items
            .map(
              (shape) =>
                `${shape.name}: ${String(shape.type)}`
            )
            .join("\n")
        );
      });
    } catch (error) {
      console.error(error);
      setMessage(getErrorMessage(error));
    }
  };

  const shrinkSelection = async (): Promise<void> => {
    setMessage("Changing width…");

    try {
      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();

        shapes.load("items/name,items/width");
        await context.sync();

        if (shapes.items.length === 0) {
          setMessage("No shape selected.");
          return;
        }

        shapes.items.forEach((shape) => {
          shape.width = Math.max(20, shape.width - 20);
        });

        await context.sync();

        setMessage(
          `Changed ${shapes.items.length} shape(s).`
        );
      });
    } catch (error) {
      console.error(error);
      setMessage(getErrorMessage(error));
    }
  };

  const autoSizeSelection = async (): Promise<void> => {
    setMessage("Applying native autosize…");

    try {
      await PowerPoint.run(async (context) => {
        const shapes = context.presentation.getSelectedShapes();

        shapes.load("items/name,items/type");
        await context.sync();

        if (shapes.items.length === 0) {
          setMessage("No shape selected.");
          return;
        }

        for (const shape of shapes.items) {
          shape.textFrame.autoSizeSetting =
            PowerPoint.ShapeAutoSize.autoSizeShapeToFitText;
        }

        await context.sync();

        setMessage(
          `Autosized ${shapes.items.length} shape(s).`
        );
      });
    } catch (error) {
      console.error(error);
      setMessage(getErrorMessage(error));
    }
  };

  return (
    <main className="app">
      <Title2>Smart Text Fit diagnostics</Title2>

      {/* <Button
        appearance="primary"
        onClick={() => {
          console.log("React click successful");
          setMessage("React click successful.");
        }}
      >
        Test React
      </Button> */}

      <Button onClick={() => void inspectSelection()}>
        Inspect selection
      </Button>

      <Button onClick={() => void shrinkSelection()}>
        Shrink width
      </Button>

      <Button onClick={() => void autoSizeSelection()}>
        Native autosize
      </Button>

      <Text
        style={{
          whiteSpace: "pre-wrap",
          overflowWrap: "anywhere",
        }}
      >
        {message}
      </Text>
    </main>
  );
};

export default App;