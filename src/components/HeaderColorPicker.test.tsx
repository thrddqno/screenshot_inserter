import { cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import HeaderColorPicker from "./HeaderColorPicker";

describe("header color picker", () => {
  afterEach(cleanup);

  it("opens an Excel-style menu and reports the chosen color", () => {
    const onChange = vi.fn();
    render(<HeaderColorPicker value="#D9D9D9" onChange={onChange} />);
    fireEvent.click(screen.getByRole("button", { name: "New header color" }));
    expect(screen.getByText("Theme Colors")).toBeVisible();
    expect(screen.getByText("Standard Colors")).toBeVisible();
    expect(screen.getByRole("menuitemradio", { name: "White, Darker 15%" })).toHaveAttribute("aria-checked", "true");
    fireEvent.click(screen.getByRole("menuitemradio", { name: "Dark Blue" }));
    expect(onChange).toHaveBeenCalledWith("#002060");
    expect(screen.queryByText("Theme Colors")).toBeNull();
  });

  it("supports No Fill and closes on Escape", () => {
    const onChange = vi.fn();
    render(<HeaderColorPicker value="#D9D9D9" onChange={onChange} />);
    fireEvent.click(screen.getByRole("button", { name: "New header color" }));
    fireEvent.click(screen.getByRole("menuitem", { name: /No Fill/ }));
    expect(onChange).toHaveBeenCalledWith("none");
    fireEvent.click(screen.getByRole("button", { name: "New header color" }));
    fireEvent.keyDown(document, { key: "Escape" });
    expect(screen.queryByText("Theme Colors")).toBeNull();
  });
});

describe("header color picker extras", () => {
  afterEach(cleanup);

  it("keeps More Colors inside the menu and applies a typed hex on OK", () => {
    const onChange = vi.fn();
    render(<HeaderColorPicker value="#D9D9D9" onChange={onChange} />);
    fireEvent.click(screen.getByRole("button", { name: "New header color" }));
    fireEvent.click(screen.getByRole("menuitem", { name: /More Colors/ }));
    expect(screen.getByRole("slider", { name: "Hue" })).toBeVisible();
    const hex = screen.getByRole("textbox");
    fireEvent.change(hex, { target: { value: "zz" } });
    fireEvent.click(screen.getByRole("button", { name: "OK" }));
    expect(screen.getByText(/Enter a color like/)).toBeVisible();
    expect(onChange).not.toHaveBeenCalled();
    fireEvent.change(hex, { target: { value: "#4472c4" } });
    fireEvent.click(screen.getByRole("button", { name: "OK" }));
    expect(onChange).toHaveBeenCalledWith("#4472C4");
  });

  it("offers Apply to selected headers when a scenario is loaded", () => {
    const onApply = vi.fn();
    render(<HeaderColorPicker value="#D9D9D9" onChange={vi.fn()} onApplyToSelection={onApply} />);
    fireEvent.click(screen.getByRole("button", { name: "New header color" }));
    fireEvent.click(screen.getByRole("menuitem", { name: /Apply to selected headers/ }));
    expect(onApply).toHaveBeenCalledOnce();
  });
});
