"""
Formula 1 Pre-Race Strategy Simulator Using Object-Oriented Python
==================================================================
A beginner-friendly, object-oriented discrete-event race simulator that
models Formula 1 tyre degradation, fuel burn, pit stops, and lap-by-lap
race progression across classic circuits.

OOP Concepts Demonstrated:
- Abstraction & Inheritance : Tyre (ABC) -> SoftTyre, MediumTyre, HardTyre
- Polymorphism              : get_lap_time_delta() overridden per tyre
- Encapsulation             : RaceCar private/protected state & methods
- Composition               : PitStrategy, Track, and RaceSimulator
"""

from abc import ABC, abstractmethod
import sys
import matplotlib.pyplot as plt


# ==============================================================================
# 1. ABSTRACTION, INHERITANCE, AND POLYMORPHISM: TYRE HIERARCHY
# ==============================================================================

class Tyre(ABC):
    """Abstract base class representing a Formula 1 tyre compound."""

    def __init__(self, name, color, base_grip_delta, wear_rate, cliff_lap):
        self.name = name
        self.color = color
        self.base_grip_delta = base_grip_delta  # Initial speed offset (sec)
        self.wear_rate = wear_rate              # Linear wear per lap (sec)
        self.cliff_lap = cliff_lap              # Lap when severe wear starts

    @abstractmethod
    def get_lap_time_delta(self, tyre_age, wear_factor=1.0):
        """
        Return the lap-time delta (in seconds) caused by this tyre at a given
        tyre_age and circuit wear_factor. Negative values mean faster laps.
        """
        pass

    def get_info(self):
        """Return a short readable description of the tyre compound."""
        return (
            f"{self.name} Tyre (Initial Pace: {self.base_grip_delta:+.2f}s, "
            f"Wear Rate: {self.wear_rate:.3f}s/lap, Cliff: ~Lap {self.cliff_lap})"
        )

    def __str__(self):
        return self.name


class SoftTyre(Tyre):
    """Fastest compound initially, but degrades quickly after its wear cliff."""

    def __init__(self):
        super().__init__(
            name="Soft",
            color="#E10600",
            base_grip_delta=-0.95,
            wear_rate=0.095,
            cliff_lap=14,
        )

    def get_lap_time_delta(self, tyre_age, wear_factor=1.0):
        effective_age = tyre_age * wear_factor
        linear_wear = effective_age * self.wear_rate
        cliff_penalty = 0.0
        if effective_age > self.cliff_lap:
            excess = effective_age - self.cliff_lap
            cliff_penalty = 0.16 * (excess ** 2)
        return self.base_grip_delta + linear_wear + cliff_penalty


class MediumTyre(Tyre):
    """Balanced compound offering good pace and steady tyre longevity."""

    def __init__(self):
        super().__init__(
            name="Medium",
            color="#FFD700",
            base_grip_delta=-0.35,
            wear_rate=0.052,
            cliff_lap=26,
        )

    def get_lap_time_delta(self, tyre_age, wear_factor=1.0):
        effective_age = tyre_age * wear_factor
        linear_wear = effective_age * self.wear_rate
        cliff_penalty = 0.0
        if effective_age > self.cliff_lap:
            excess = effective_age - self.cliff_lap
            cliff_penalty = 0.09 * (excess ** 2)
        return self.base_grip_delta + linear_wear + cliff_penalty


class HardTyre(Tyre):
    """Most durable compound; slower initially but ideal for long stints."""

    def __init__(self):
        super().__init__(
            name="Hard",
            color="#4A90E2",
            base_grip_delta=0.25,
            wear_rate=0.026,
            cliff_lap=40,
        )

    def get_lap_time_delta(self, tyre_age, wear_factor=1.0):
        effective_age = tyre_age * wear_factor
        linear_wear = effective_age * self.wear_rate
        cliff_penalty = 0.0
        if effective_age > self.cliff_lap:
            excess = effective_age - self.cliff_lap
            cliff_penalty = 0.05 * (excess ** 2)
        return self.base_grip_delta + linear_wear + cliff_penalty


def create_tyre(compound_name):
    """Factory helper that returns the matching Tyre subclass object."""
    normalized = compound_name.strip().capitalize()
    tyre_map = {
        "Soft": SoftTyre,
        "Medium": MediumTyre,
        "Hard": HardTyre,
    }
    if normalized not in tyre_map:
        raise ValueError(
            f"Invalid tyre compound '{compound_name}'. Choose Soft, Medium, or Hard."
        )
    return tyre_map[normalized]()


# ==============================================================================
# 2. COMPOSITION CLASSES: PIT STRATEGY AND TRACK
# ==============================================================================

class PitStrategy:
    """Represents a driver's starting tyre and planned pit-stop schedule."""

    def __init__(self, starting_tyre, pit_stops):
        """
        starting_tyre : str ('Soft', 'Medium', or 'Hard')
        pit_stops     : dict mapping {pit_lap (int): next_compound (str)}
        """
        self.starting_tyre = starting_tyre.strip().capitalize()
        self.pit_stops = {
            int(lap): comp.strip().capitalize()
            for lap, comp in sorted(pit_stops.items())
        }

    def get_pit_compound(self, lap_number):
        """Return the replacement tyre name if pitting on lap_number, else None."""
        return self.pit_stops.get(lap_number, None)

    def get_num_stops(self):
        """Return total number of planned pit stops."""
        return len(self.pit_stops)

    def validate(self, total_laps):
        """Verify that starting tyre, pit laps, and compounds are valid."""
        valid_compounds = {"Soft", "Medium", "Hard"}
        if self.starting_tyre not in valid_compounds:
            raise ValueError(f"Invalid starting tyre: {self.starting_tyre}")

        for lap, compound in self.pit_stops.items():
            if lap < 2 or lap >= total_laps:
                raise ValueError(
                    f"Pit lap {lap} must be between 2 and {total_laps - 1}."
                )
            if compound not in valid_compounds:
                raise ValueError(f"Invalid pit tyre compound: {compound}")

    def get_summary(self):
        """Return a compact string summary such as 'Medium -> Hard (L22)'."""
        parts = [self.starting_tyre]
        for lap, compound in self.pit_stops.items():
            parts.append(f"{compound} (L{lap})")
        return " -> ".join(parts)


class Track:
    """Stores physical and strategic characteristics of an F1 circuit."""

    def __init__(self, name, country, total_laps, base_lap_time, pit_stop_loss, wear_factor):
        self.name = name
        self.country = country
        self.total_laps = total_laps
        self.base_lap_time = base_lap_time   # Baseline lap time in seconds
        self.pit_stop_loss = pit_stop_loss   # Extra time lost during a pit stop
        self.wear_factor = wear_factor       # Circuit tyre wear multiplier

    def get_fuel_burn_bonus(self, lap_number):
        """
        Cars become lighter as fuel burns off, gaining up to ~1.50 seconds
        per lap by the end of the Grand Prix.
        """
        progress = (lap_number - 1) / max(1, self.total_laps - 1)
        return 1.50 * progress

    def get_summary(self):
        """Return a readable summary of circuit parameters."""
        return (
            f"{self.name} ({self.country}) | Laps: {self.total_laps} | "
            f"Base Lap: {self.base_lap_time:.1f}s | Pit Loss: {self.pit_stop_loss:.1f}s | "
            f"Wear Factor: {self.wear_factor:.2f}x"
        )


# ==============================================================================
# 3. ENCAPSULATION: RACE CAR CLASS
# ==============================================================================

class RaceCar:
    """
    Models an individual F1 car & driver with encapsulated telemetry state.
    Internal attributes (_current_tyre, _tyre_age, _total_time, _lap_times)
    are updated strictly through controlled methods.
    """

    def __init__(self, driver_name, team_name, base_pace, strategy, is_user=False):
        self.driver_name = driver_name
        self.team_name = team_name
        self.base_pace = base_pace      # Driver + car pace offset (sec/lap)
        self.strategy = strategy        # Composition: PitStrategy object
        self.is_user = is_user

        # Encapsulated (protected) race state
        self._current_tyre = create_tyre(strategy.starting_tyre)
        self._tyre_age = 0
        self._total_time = 0.0
        self._lap_times = []
        self._cumulative_times = []
        self._pit_laps_taken = []

    def reset(self):
        """Reset car telemetry to the start of the race."""
        self._current_tyre = create_tyre(self.strategy.starting_tyre)
        self._tyre_age = 0
        self._total_time = 0.0
        self._lap_times = []
        self._cumulative_times = []
        self._pit_laps_taken = []

    def pit_stop(self, new_compound_name, lap_number):
        """Change tyres during a pit stop and reset tyre age to zero."""
        self._current_tyre = create_tyre(new_compound_name)
        self._tyre_age = 0
        self._pit_laps_taken.append(lap_number)

    def run_lap(self, lap_number, track):
        """
        Simulate one racing lap for this car and update internal state.
        Returns (lap_time, pitted, new_compound_name).
        """
        pit_loss = 0.0
        pitted = False
        new_compound = self.strategy.get_pit_compound(lap_number)

        # Compute tyre performance on current tyres before pitting at lap end
        tyre_delta = self._current_tyre.get_lap_time_delta(
            self._tyre_age, track.wear_factor
        )
        fuel_bonus = track.get_fuel_burn_bonus(lap_number)

        if new_compound is not None:
            pit_loss = track.pit_stop_loss
            pitted = True

        lap_time = (
            track.base_lap_time
            + self.base_pace
            + tyre_delta
            - fuel_bonus
            + pit_loss
        )

        # Update encapsulated telemetry
        self._total_time += lap_time
        self._lap_times.append(lap_time)
        self._cumulative_times.append(self._total_time)

        if pitted:
            self.pit_stop(new_compound, lap_number)
        else:
            self._tyre_age += 1

        return lap_time, pitted, new_compound

    # Getter methods preserving encapsulation
    def get_total_time(self):
        return self._total_time

    def get_current_tyre(self):
        return self._current_tyre

    def get_tyre_age(self):
        return self._tyre_age

    def get_lap_times(self):
        return list(self._lap_times)

    def get_cumulative_times(self):
        return list(self._cumulative_times)

    def get_pit_laps_taken(self):
        return list(self._pit_laps_taken)


# ==============================================================================
# 4. COMPOSITION: RACE SIMULATOR ENGINE
# ==============================================================================

class RaceSimulator:
    """Brings together a Track and multiple RaceCar objects to run a Grand Prix."""

    def __init__(self, track, cars):
        self.track = track
        self.cars = cars
        self.lap_leaders = []
        self.lead_changes = []
        self.position_history = {car.driver_name: [] for car in cars}
        self.gap_to_leader_history = {car.driver_name: [] for car in cars}

    @staticmethod
    def format_race_time(total_seconds):
        """Format seconds into HH:MM:SS.sss or MM:SS.sss."""
        hours = int(total_seconds // 3600)
        minutes = int((total_seconds % 3600) // 60)
        seconds = total_seconds % 60
        if hours > 0:
            return f"{hours:d}:{minutes:02d}:{seconds:06.3f}"
        return f"{minutes:02d}:{seconds:06.3f}"

    def run_simulation(self, verbose=True):
        """Execute the race lap-by-lap, tracking leaders, pit stops, and gaps."""
        for car in self.cars:
            car.strategy.validate(self.track.total_laps)
            car.reset()

        self.lap_leaders = []
        self.lead_changes = []
        self.position_history = {car.driver_name: [] for car in self.cars}
        self.gap_to_leader_history = {car.driver_name: [] for car in self.cars}

        previous_leader = None

        if verbose:
            print("=" * 84)
            print(f"F1 PRE-RACE STRATEGY SIMULATOR  |  {self.track.name.upper()} GRAND PRIX")
            print(self.track.get_summary())
            print("=" * 84)
            print(f"{'Lap':<5} {'Race Leader':<20} {'Tyre':<8} {'Gap to P2':<11} {'Race Events'}")
            print("-" * 84)

        for lap in range(1, self.track.total_laps + 1):
            events = []

            for car in self.cars:
                _, pitted, new_compound = car.run_lap(lap, self.track)
                if pitted:
                    events.append(f"PIT: {car.driver_name} -> {new_compound}")

            # Rank cars by cumulative total race time
            standings = sorted(self.cars, key=lambda c: c.get_total_time())
            leader = standings[0]
            leader_time = leader.get_total_time()
            second_gap = standings[1].get_total_time() - leader_time if len(standings) > 1 else 0.0

            self.lap_leaders.append(leader.driver_name)

            if previous_leader is not None and leader.driver_name != previous_leader:
                change_msg = f"LEAD CHANGE: {leader.driver_name} overtakes {previous_leader}!"
                events.insert(0, change_msg)
                self.lead_changes.append((lap, previous_leader, leader.driver_name))
            previous_leader = leader.driver_name

            # Record position and gap history for visualization
            for pos, car in enumerate(standings, start=1):
                self.position_history[car.driver_name].append(pos)
                self.gap_to_leader_history[car.driver_name].append(
                    car.get_total_time() - leader_time
                )

            if verbose:
                # Print key laps: first 5, last 3, every 5th lap, or any event lap
                show_lap = (
                    lap <= 5
                    or lap >= self.track.total_laps - 2
                    or lap % 5 == 0
                    or len(events) > 0
                )
                if show_lap:
                    event_text = " | ".join(events) if events else "-"
                    gap_text = f"+{second_gap:.2f}s"
                    print(
                        f"{lap:<5} {leader.driver_name:<20} "
                        f"{leader.get_current_tyre().name:<8} "
                        f"{gap_text:<11} {event_text}"
                    )

        if verbose:
            self.print_final_standings()

        return self.get_standings()

    def get_standings(self):
        """Return cars sorted by lowest cumulative race time."""
        return sorted(self.cars, key=lambda c: c.get_total_time())

    def print_final_standings(self):
        """Display the final classification table and announce the winner."""
        standings = self.get_standings()
        winner = standings[0]
        winner_time = winner.get_total_time()

        print("=" * 84)
        print("FINAL RACE STANDINGS")
        print("=" * 84)
        print(
            f"{'Pos':<5} {'Driver':<20} {'Strategy':<34} "
            f"{'Total Time':<12} {'Gap'}"
        )
        print("-" * 84)

        for pos, car in enumerate(standings, start=1):
            gap = car.get_total_time() - winner_time
            gap_str = "WINNER" if pos == 1 else f"+{gap:.3f}s"
            tag = " *" if car.is_user else ""
            driver_label = f"{car.driver_name}{tag}"
            print(
                f"P{pos:<4} {driver_label:<20} {car.strategy.get_summary():<34} "
                f"{self.format_race_time(car.get_total_time()):<12} {gap_str}"
            )

        print("-" * 84)
        print(f"FINAL WINNER: {winner.driver_name} ({winner.team_name})")
        print(f"Winning Strategy : {winner.strategy.get_summary()}")
        print(f"Total Lead Changes: {len(self.lead_changes)}  (* = User Car)")
        print("=" * 84)

    def plot_race_progression(self, save_path=None, show_plot=True):
        """
        Plot a two-panel matplotlib chart showing:
          1. Cumulative Gap to Race Leader (seconds) lap-by-lap with pit markers
          2. Race Position Progression (P1 to P5) lap-by-lap
        """
        laps = list(range(1, self.track.total_laps + 1))
        colors = ["#00B894", "#1E41FF", "#DC0000", "#FF8700", "#6C5CE7"]

        fig, (ax1, ax2) = plt.subplots(
            2, 1, figsize=(11, 7.5), sharex=True,
            gridspec_kw={"height_ratios": [1.35, 1.0]}
        )

        # Panel 1: Gap to Leader
        for idx, car in enumerate(self.cars):
            color = colors[idx % len(colors)]
            linewidth = 2.6 if car.is_user else 1.8
            linestyle = "-" if car.is_user else "--"
            label = f"{car.driver_name} ({car.strategy.get_summary()})"
            if car.is_user:
                label = "[USER] " + label

            gaps = self.gap_to_leader_history[car.driver_name]
            ax1.plot(laps, gaps, label=label, color=color, linewidth=linewidth, linestyle=linestyle)

            # Mark pit-stop laps
            pit_laps = car.get_pit_laps_taken()
            pit_gaps = [gaps[lap - 1] for lap in pit_laps]
            ax1.scatter(pit_laps, pit_gaps, color=color, edgecolor="black", s=55, zorder=5)

        ax1.set_title(
            f"F1 Race Strategy Simulation — {self.track.name} Grand Prix ({self.track.total_laps} Laps)",
            fontsize=13, fontweight="bold", pad=10
        )
        ax1.set_ylabel("Gap to Race Leader (s)", fontsize=10, fontweight="bold")
        ax1.invert_yaxis()  # Leader at the top (0.0 s)
        ax1.grid(True, linestyle=":", alpha=0.6)
        ax1.legend(loc="lower left", fontsize=8.5, framealpha=0.92)

        # Panel 2: Race Position Progression
        for idx, car in enumerate(self.cars):
            color = colors[idx % len(colors)]
            linewidth = 2.6 if car.is_user else 1.8
            linestyle = "-" if car.is_user else "--"
            positions = self.position_history[car.driver_name]
            ax2.step(laps, positions, where="mid", color=color, linewidth=linewidth, linestyle=linestyle, label=car.driver_name)

        ax2.set_xlabel("Lap Number", fontsize=10, fontweight="bold")
        ax2.set_ylabel("Race Position", fontsize=10, fontweight="bold")
        ax2.set_yticks(range(1, len(self.cars) + 1))
        ax2.set_yticklabels([f"P{i}" for i in range(1, len(self.cars) + 1)])
        ax2.invert_yaxis()  # P1 at the top
        ax2.grid(True, linestyle=":", alpha=0.6)
        ax2.set_xlim(1, self.track.total_laps)

        plt.tight_layout()
        if save_path:
            plt.savefig(save_path, dpi=220, bbox_inches="tight")
        if show_plot:
            plt.show()
        else:
            plt.close(fig)


# ==============================================================================
# 5. STATIC PRESET F1 DATA (CIRCUITS & AI RIVALS)
# ==============================================================================

def get_preset_tracks():
    """Return dictionary of 3 hardcoded classic F1 circuits."""
    return {
        "1": Track("Monza", "Italy", total_laps=53, base_lap_time=81.5, pit_stop_loss=23.5, wear_factor=0.85),
        "2": Track("Silverstone", "United Kingdom", total_laps=52, base_lap_time=89.0, pit_stop_loss=21.0, wear_factor=1.20),
        "3": Track("Monaco", "Monaco", total_laps=78, base_lap_time=74.5, pit_stop_loss=20.5, wear_factor=0.70),
    }


def get_preset_rivals(track):
    """Create 4 AI rival RaceCar objects with realistic strategies scaled to track length."""
    laps = track.total_laps
    stop_early = int(laps * 0.27)
    stop_mid_late = int(laps * 0.54)
    stop_late = int(laps * 0.65)
    stop_verylate = int(laps * 0.72)

    return [
        RaceCar(
            driver_name="Max Verstappen",
            team_name="Red Bull Racing",
            base_pace=-0.18,
            strategy=PitStrategy("Soft", {stop_early: "Hard"}),
        ),
        RaceCar(
            driver_name="Lewis Hamilton",
            team_name="Scuderia Ferrari",
            base_pace=-0.12,
            strategy=PitStrategy("Soft", {stop_early: "Medium", stop_late: "Soft"}),
        ),
        RaceCar(
            driver_name="Charles Leclerc",
            team_name="Scuderia Ferrari",
            base_pace=-0.14,
            strategy=PitStrategy("Medium", {stop_mid_late: "Hard"}),
        ),
        RaceCar(
            driver_name="Lando Norris",
            team_name="McLaren Racing",
            base_pace=-0.15,
            strategy=PitStrategy("Hard", {stop_verylate: "Soft"}),
        ),
    ]


# ==============================================================================
# 6. INTERACTIVE USER MODE & AUTOMATED DEMO MODE
# ==============================================================================

def ask_tyre_choice(prompt_text):
    """Prompt user until they enter Soft, Medium, or Hard."""
    while True:
        choice = input(prompt_text).strip().capitalize()
        if choice in ("Soft", "Medium", "Hard"):
            return choice
        print("  Invalid tyre! Please enter Soft, Medium, or Hard.")


def ask_int_in_range(prompt_text, min_val, max_val):
    """Prompt user until they enter an integer within [min_val, max_val]."""
    while True:
        raw = input(prompt_text).strip()
        if raw.isdigit():
            val = int(raw)
            if min_val <= val <= max_val:
                return val
        print(f"  Invalid input! Please enter a whole number between {min_val} and {max_val}.")


def run_interactive_simulation():
    """Run the full interactive CLI pre-race strategy setup and simulation."""
    tracks = get_preset_tracks()

    print("\n" + "=" * 68)
    print("   FORMULA 1 PRE-RACE STRATEGY SIMULATOR (INTERACTIVE MODE)")
    print("=" * 68)
    print("Available Circuits:")
    for key, trk in tracks.items():
        print(f"  [{key}] {trk.get_summary()}")

    track_key = ""
    while track_key not in tracks:
        track_key = input("\nSelect a circuit (1, 2, or 3): ").strip()
        if track_key not in tracks:
            print("  Please choose 1, 2, or 3.")
    selected_track = tracks[track_key]

    driver_name = input("Enter your Driver Name [default: Alex Mercer]: ").strip() or "Alex Mercer"
    team_name = input("Enter your Team Name   [default: Apex GP]: ").strip() or "Apex GP"

    print("\nAvailable Tyre Compounds:")
    for comp in (SoftTyre(), MediumTyre(), HardTyre()):
        print("  -", comp.get_info())

    starting_tyre = ask_tyre_choice("\nChoose Starting Tyre (Soft/Medium/Hard): ")
    num_stops = ask_int_in_range("Number of Pit Stops (1 or 2): ", 1, 2)

    pit_stops = {}
    min_lap = 2
    for stop_idx in range(1, num_stops + 1):
        max_lap = selected_track.total_laps - (num_stops - stop_idx) - 1
        pit_lap = ask_int_in_range(
            f"  Pit Stop #{stop_idx} - Enter Lap Number ({min_lap} to {max_lap}): ",
            min_lap,
            max_lap,
        )
        next_tyre = ask_tyre_choice(
            f"  Pit Stop #{stop_idx} - Replacement Tyre (Soft/Medium/Hard): "
        )
        pit_stops[pit_lap] = next_tyre
        min_lap = pit_lap + 2

    user_strategy = PitStrategy(starting_tyre, pit_stops)
    user_car = RaceCar(
        driver_name=driver_name,
        team_name=team_name,
        base_pace=-0.16,
        strategy=user_strategy,
        is_user=True,
    )

    all_cars = [user_car] + get_preset_rivals(selected_track)
    simulator = RaceSimulator(selected_track, all_cars)
    simulator.run_simulation(verbose=True)
    simulator.plot_race_progression(show_plot=True)
    return simulator


def run_demo_simulation(save_chart_path=None, show_plot=False):
    """
    Non-interactive automated test mode with preset user inputs.
    Compares a balanced Medium -> Hard (Lap 21) user strategy at Silverstone
    against four AI rivals running varied 1-stop and 2-stop strategies.
    """
    tracks = get_preset_tracks()
    selected_track = tracks["2"]  # Silverstone (52 laps, wear_factor=1.20)

    user_strategy = PitStrategy("Medium", {21: "Hard"})
    user_car = RaceCar(
        driver_name="Alex Mercer",
        team_name="Apex GP",
        base_pace=-0.16,
        strategy=user_strategy,
        is_user=True,
    )

    all_cars = [user_car] + get_preset_rivals(selected_track)
    simulator = RaceSimulator(selected_track, all_cars)
    simulator.run_simulation(verbose=True)
    simulator.plot_race_progression(save_path=save_chart_path, show_plot=show_plot)
    return simulator


if __name__ == "__main__":
    if "--demo" in sys.argv:
        run_demo_simulation(save_chart_path=None, show_plot=False)
    else:
        run_interactive_simulation()
