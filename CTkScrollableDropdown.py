# FILE: CTkScrollableDropdown.py
import customtkinter as ctk
from typing import List, Optional, Callable


class CTkScrollableDropdown(ctk.CTkFrame):
    """
    A custom scrollable and searchable dropdown widget for customtkinter.
    It combines a CTkEntry for input/search, a CTkButton to toggle the dropdown,
    and a Toplevel window with a CTkScrollableFrame to display the options.
    """

    def __init__(self,
                 master: ctk.CTkBaseClass,
                 values: Optional[List[str]] = None,
                 command: Optional[Callable[[str], None]] = None,
                 state: str = "normal",
                 autocomplete: bool = False,
                 placeholder_text: str = "",
                 **kwargs):
        super().__init__(master, **kwargs)

        self.values = values or []
        self.command = command
        self.autocomplete = autocomplete
        self._dropdown_toplevel: Optional[ctk.CTkToplevel] = None
        self._scrollable_frame: Optional[ctk.CTkScrollableFrame] = None

        self.configure(fg_color="transparent")
        self.grid_columnconfigure(0, weight=1)

        self.entry = ctk.CTkEntry(
            self, state=state, placeholder_text=placeholder_text,
            text_color=("black", "white")
        )
        self.entry.grid(row=0, column=0, sticky="ew")

        self.button = ctk.CTkButton(
            self, text="▼", width=30, state=state,
            command=self._toggle_dropdown, text_color=("black", "white")
        )
        self.button.grid(row=0, column=1, padx=(5, 0))

        # Bindings para interação do usuário
        self.entry.bind("<KeyRelease>", self._on_key_release, add="+")
        self.bind("<Configure>", self._reposition_dropdown)
        self.winfo_toplevel().bind("<Button-1>", self._on_toplevel_click, add="+")

    def _on_key_release(self, event=None) -> None:
        """Shows the dropdown with filtered results when the user types."""
        if self.autocomplete:
            # <<< ALTERAÇÃO 2: Chama _show_dropdown para filtrar os resultados com base na digitação
            self._show_dropdown(show_all=False)

    def _toggle_dropdown(self) -> None:
        """Toggles the visibility of the dropdown list."""
        if self._dropdown_toplevel and self._dropdown_toplevel.winfo_exists():
            self._hide_dropdown()
        else:
            # <<< ALTERAÇÃO 2: Mostra todas as opções ao clicar no botão do dropdown
            self._show_dropdown(show_all=True)

    def _reposition_dropdown(self, event=None):
        """Repositions the dropdown to be just below the entry widget."""
        if self._dropdown_toplevel and self._dropdown_toplevel.winfo_exists():
            x = self.entry.winfo_rootx()
            y = self.entry.winfo_rooty() + self.entry.winfo_height()
            self._dropdown_toplevel.geometry(f"+{x}+{y}")

    def _update_list(self, values: List[str]):
        """Clears and repopulates the dropdown list with new values."""
        if not self._scrollable_frame:
            return
        for widget in self._scrollable_frame.winfo_children():
            widget.destroy()
        for value in values:
            btn = ctk.CTkButton(
                self._scrollable_frame, text=value, anchor="w", fg_color="transparent",
                hover_color=("gray85", "gray28"),
                text_color=("black", "white"),
                command=lambda v=value: self._select_item(v)
            )
            btn.pack(fill="x", padx=5, pady=2)

    # <<< ALTERAÇÃO 2: A assinatura do método foi alterada para aceitar 'show_all'
    def _show_dropdown(self, show_all: bool = False) -> None:
        """
        Creates and displays the dropdown Toplevel window with values.

        Args:
            show_all (bool): If True, shows all values, ignoring the entry text.
                           If False, filters values based on entry text (for autocomplete).
        """
        filtered_values = self.values
        # <<< ALTERAÇÃO 2: A lógica de filtragem agora depende do parâmetro 'show_all'
        if self.autocomplete and not show_all:
            current_text = self.entry.get().lower()
            if current_text:
                filtered_values = [v for v in self.values if current_text in v.lower()]

        if not filtered_values:
            self._hide_dropdown()
            return

        if not (self._dropdown_toplevel and self._dropdown_toplevel.winfo_exists()):
            self._dropdown_toplevel = ctk.CTkToplevel(self)
            self._dropdown_toplevel.overrideredirect(True)
            self._dropdown_toplevel.attributes("-topmost", True)
            self._dropdown_toplevel.bind("<Escape>", lambda e: self._hide_dropdown())

            width = self.entry.winfo_width() + self.button.winfo_width() + 5
            max_height = 200
            self._dropdown_toplevel.geometry(f"{width}x{max_height}")

            fg_color = self._apply_appearance_mode(ctk.ThemeManager.theme["CTkFrame"]["fg_color"])
            self._scrollable_frame = ctk.CTkScrollableFrame(self._dropdown_toplevel, fg_color=fg_color)
            self._scrollable_frame.pack(expand=True, fill="both")

        self._reposition_dropdown()
        self._update_list(filtered_values)
        self._dropdown_toplevel.lift()
        self.entry.focus()

    def _select_item(self, value: str) -> None:
        """Sets the entry text to the selected value and closes the dropdown."""
        self.set(value)
        self._hide_dropdown()
        if self.command:
            self.command(value)

    def _hide_dropdown(self) -> None:
        """Destroys the dropdown Toplevel window if it exists."""
        if self._dropdown_toplevel and self._dropdown_toplevel.winfo_exists():
            self._dropdown_toplevel.destroy()
        self._dropdown_toplevel = None

    def _on_toplevel_click(self, event=None) -> None:
        """Hides the dropdown if the user clicks outside of this widget."""
        if not self._dropdown_toplevel or not self._dropdown_toplevel.winfo_exists():
            return

        x, y = event.x_root, event.y_root

        self_x, self_y, self_w, self_h = self.winfo_rootx(), self.winfo_rooty(), self.winfo_width(), self.winfo_height()
        is_in_self = self_x <= x <= self_x + self_w and self_y <= y <= self_y + self_h

        drop_x, drop_y, drop_w, drop_h = self._dropdown_toplevel.winfo_rootx(), self._dropdown_toplevel.winfo_rooty(), self._dropdown_toplevel.winfo_width(), self._dropdown_toplevel.winfo_height()
        is_in_dropdown = drop_x <= x <= drop_x + drop_w and drop_y <= y <= drop_y + drop_h

        if not (is_in_self or is_in_dropdown):
            self._hide_dropdown()

    def get(self) -> str:
        """Returns the current text in the entry widget."""
        return self.entry.get()

    def set(self, value: str) -> None:
        """Sets the text of the entry widget."""
        current_state = self.entry.cget("state")
        self.entry.configure(state="normal")
        self.entry.delete(0, "end")
        if value:
            self.entry.insert(0, value)
        self.entry.configure(state=current_state)

    def configure(self, require_redraw=False, **kwargs) -> None:
        """
        Configures widget properties. Handles 'values' and 'state' specifically
        before passing other arguments to the parent CTkFrame.
        """
        if "values" in kwargs:
            self.values = kwargs.pop("values")
            if self._dropdown_toplevel and self._dropdown_toplevel.winfo_exists():
                self._show_dropdown()

        if "state" in kwargs:
            new_state = kwargs.pop("state")
            self.entry.configure(state=new_state)
            self.button.configure(state=new_state)
            if new_state == "disabled":
                self._hide_dropdown()

        super().configure(**kwargs)