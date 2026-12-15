import { cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import HeaderColorPicker from "./HeaderColorPicker";

describe("header color picker", () => {
  afterEach(cleanup);

  it("opens an Excel-style menu and reports the chosen color", () => {
    const onChange = vi.fn();
    render(<HeaderColorPicker value="#D9D9D9" onChange={onChange} />);
    fireEvent.click(screen.getByRole("button", { name: "Header color" }));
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
    fireEvent.click(screen.getByRole("button", { name: "Header color" }));
    fireEvent.click(screen.getByRole("menuitem", { name: /No Fill/ }));
    expect(onChange).toHaveBeenCalledWith("none");
    fireEvent.click(screen.getByRole("button", { name: "Header color" }));
    fireEvent.keyDown(document, { key: "Escape" });
    expect(screen.queryByText("Theme Colors")).toBeNull();
  });
});
