from collections import defaultdict
from copy import copy
from datetime import datetime
from itertools import permutations, product
import math
import re
import zipfile

from openpyxl import Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter


ALLOWED_SLOT_MINUTES = (5, 10, 15)

SLOT_MINUTES = 5


def set_slot_minutes(minutes):
    """Set the scheduling granularity (5, 10 or 15 minutes).

    Everything is measured in slots, so this changes how finely the day is
    divided. Call it before building a schedule; all phase durations are
    rounded up to whole slots, so a coarser setting produces a tidier but
    slightly more padded timetable.
    """
    global SLOT_MINUTES

    if minutes not in ALLOWED_SLOT_MINUTES:
        allowed = ", ".join(str(value) for value in ALLOWED_SLOT_MINUTES)
        raise ValueError(f"Slot size must be one of: {allowed} minutes.")

    SLOT_MINUTES = minutes
    return SLOT_MINUTES
LUNCH_MINUTES = 30
ALLOWED_LUNCH_MINUTES = (30, 45, 60)  # the quick picks
CUSTOM_LUNCH_RANGE = (5, 180)  # limits for a typed-in length

# Whether the day has a lunch break at all. Switched off, no lunch block is
# placed for groups or assessors and the Assessor Lunches sheet is omitted.
LUNCH_ENABLED = True

# Whether everyone breaks at the same moment rather than groups staggering.
LUNCH_TOGETHER = False


def set_lunch_minutes(minutes):
    """Set the length of the lunch block, in minutes.

    30, 45 and 60 are the quick picks; any whole number of minutes inside
    CUSTOM_LUNCH_RANGE may be typed in instead.

    The block is contiguous and is placed inside the configured lunch window,
    so the window must be at least this wide.
    """
    global LUNCH_MINUTES

    shortest, longest = CUSTOM_LUNCH_RANGE
    if minutes != int(minutes) or not shortest <= minutes <= longest:
        raise ValueError(f"Lunch must be between {shortest} and {longest} minutes.")

    LUNCH_MINUTES = minutes
    return LUNCH_MINUTES


def set_lunch_enabled(enabled):
    """Turn the lunch break on or off for the whole day."""
    global LUNCH_ENABLED

    LUNCH_ENABLED = bool(enabled)
    return LUNCH_ENABLED


def set_lunch_together(together):
    """Require every participant and assessor to break at the same minute.

    The window is collapsed to a single start time by the caller, so the only
    lunch the engines can place is the shared one. This is a hard constraint:
    the rest of the day moves around it rather than the lunch sliding, and a
    day that cannot clear that slot fails loudly instead of quietly giving
    someone a different lunch.
    """
    global LUNCH_TOGETHER

    LUNCH_TOGETHER = bool(together)
    return LUNCH_TOGETHER
# How many lunch-placement combinations the refinement pass may try.
LUNCH_REFINEMENT_LIMIT = 64

# How many of the best structures get a lunch-refinement pass. Lunch placement
# changes which structure is actually best, so refining only the single winner
# locks in a choice made under a poor lunch assumption.
STRUCTURE_REFINEMENT_COUNT = 12

# Assessments may run this far past End Time to finish on the same day rather
# than pushing a single remaining tool onto a whole extra day.
OVERRUN_GRACE_MINUTES = 40

# Above this many combinations the search keeps the narrower (pinned) rotation
# set, so large setups stay responsive instead of grinding for minutes.
WIDENED_SEARCH_LIMIT = 30_000

# Gaps at or under this length are treated as normal breathing room between
# exercises and are not penalised; anything longer counts as a parked group.
ACCEPTABLE_GAP_MINUTES = 30

# How much later the day may run in exchange for keeping every group engaged.
# The day length is compared in bands of this size, so a schedule can finish a
# little later to avoid parking a group for hours, but not hours later.
WAIT_TOLERANCE_MINUTES = 60

LUNCH_WINDOW_START_MINUTE = 12 * 60
LUNCH_WINDOW_END_MINUTE = 16 * 60
OUTPUT_FILE = "DC_Schedule.xlsx"
FONT_NAME = "Montserrat"


ASSESSOR_COLORS = [
    "FFE070", "9DC3E6", "A9D18E", "C6A0DC",
    "F4B183", "B7DEE8", "D9EAD3", "F8CBAD",
]


def round_up_to_slots(minutes):
    if minutes <= 0:
        return 0
    return int(math.ceil(minutes / SLOT_MINUTES))


def slots_to_minutes(slots):
    return slots * SLOT_MINUTES


def rounded_duration(minutes):
    slots = round_up_to_slots(minutes)
    return slots, slots_to_minutes(slots)


def minutes_from_time(value):
    return value.hour * 60 + value.minute


def read_positive_int(prompt):
    while True:
        try:
            number = int(input(prompt).strip())
            if number > 0:
                return number
        except ValueError:
            pass
        print("Please enter a positive whole number.")


def read_minimum_int(prompt, minimum):
    while True:
        try:
            number = int(input(prompt).strip())
            if number >= minimum:
                return number
        except ValueError:
            pass
        print(f"Please enter a whole number of at least {minimum}.")


def read_non_negative_int(prompt):
    while True:
        try:
            number = int(input(prompt).strip())
            if number >= 0:
                return number
        except ValueError:
            pass
        print("Please enter zero or a positive whole number.")


def read_time(prompt):
    while True:
        value = input(prompt).strip()
        try:
            return datetime.strptime(value, "%H:%M")
        except ValueError:
            print("Please enter time in HH:MM format, for example 09:30.")


def read_end_time(start_time):
    start_minute = minutes_from_time(start_time)
    while True:
        end_time = read_time("DC end time (HH:MM): ")
        if minutes_from_time(end_time) > start_minute:
            return end_time
        print("End time must be later than the start time.")


def read_yes_no(prompt):
    while True:
        value = input(prompt).strip().lower()
        if value in ("y", "yes"):
            return True
        if value in ("n", "no"):
            return False
        print("Please enter y or n.")


def collect_optional_names(count, label, prefix):
    if not read_yes_no(f"Do you want to enter {label} names? (y/n): "):
        return [""] * count

    names = []
    for index in range(1, count + 1):
        names.append(input(f"Enter {label} name for {prefix}{index}: ").strip())
    return names


def lunch_slots():
    if not LUNCH_ENABLED:
        return 0
    return round_up_to_slots(LUNCH_MINUTES)


def collect_inputs():
    print("Enter Development Center schedule details")
    candidates = read_positive_int("Number of candidates: ")
    assessors = read_minimum_int("Number of assessors: ", 1)
    start_time = read_time("Start time (HH:MM): ")
    end_time = read_end_time(start_time)
    context_minutes = read_non_negative_int("Context setting duration (minutes): ")
    tool_count = read_minimum_int("Number of tools: ", 2)
    assessor_names = collect_optional_names(assessors, "assessor", "A")
    participant_names = collect_optional_names(candidates, "participant", "P")

    start_minute = minutes_from_time(start_time)
    end_minute = minutes_from_time(end_time)
    slots_per_day = (end_minute - start_minute) // SLOT_MINUTES

    if slots_per_day <= 0:
        raise ValueError("The DC day is too short for a 5-minute schedule.")

    lunch_window_start = max(start_minute, LUNCH_WINDOW_START_MINUTE)
    lunch_window_end = min(end_minute, LUNCH_WINDOW_END_MINUTE)
    if lunch_window_end - lunch_window_start < LUNCH_MINUTES:
        raise ValueError("The DC day must include at least 30 minutes inside 12:00-16:00.")

    tools = []
    for index in range(1, tool_count + 1):
        print(f"\nTool {index}")
        name = input("Tool name: ").strip()
        while not name:
            print("Tool name cannot be empty.")
            name = input("Tool name: ").strip()

        if "bei" in name.lower():
            instruction_minutes = 0
            print("Instruction time set to 0 because tool name contains 'bei'.")
        else:
            instruction_minutes = read_non_negative_int("Instruction time (minutes): ")

        preparation_minutes = read_non_negative_int("Preparation time (minutes): ")
        execution_minutes = read_non_negative_int("Execution time (minutes): ")
        scoring_minutes = read_non_negative_int("Scoring time (minutes): ")

        instruction_slots, rounded_instruction_minutes = rounded_duration(instruction_minutes)
        preparation_slots, rounded_preparation_minutes = rounded_duration(preparation_minutes)
        execution_slots, rounded_execution_minutes = rounded_duration(execution_minutes)
        scoring_slots, rounded_scoring_minutes = rounded_duration(scoring_minutes)

        tools.append({
            "index": index - 1,
            "name": name,
            "instruction_slots": instruction_slots,
            "preparation_slots": preparation_slots,
            "execution_slots": execution_slots,
            "scoring_slots": scoring_slots,
            "instruction_minutes": rounded_instruction_minutes,
            "preparation_minutes": rounded_preparation_minutes,
            "execution_minutes": rounded_execution_minutes,
            "scoring_minutes": rounded_scoring_minutes,
        })

    context_slots, rounded_context_minutes = rounded_duration(context_minutes)
    if context_slots > slots_per_day:
        raise ValueError("Context setting duration is longer than one DC day.")

    return {
        "candidates": candidates,
        "assessors": assessors,
        "start_time": start_time,
        "end_time": end_time,
        "start_minute": start_minute,
        "end_minute": end_minute,
        "slots_per_day": slots_per_day,
        "assessment_slots_per_day": slots_per_day,
        "context_slots": context_slots,
        "context_minutes": rounded_context_minutes,
        "tools": tools,
        "assessor_names": assessor_names,
        "participant_names": participant_names,
    }


# The first sheet of the workbook. It carries the day's summary and the only
# place names are typed; every other sheet reads those names by formula, so a
# name typed once appears everywhere and a blank falls back to the code.
SUMMARY_SHEET = "Summary"


def summary_layout(inputs):
    """Row numbers on the Summary sheet.

    Both the sheet writer and the formulas that point at it derive their rows
    from here, so the two can never drift apart.
    """
    day_header = 4
    day_first = day_header + 1
    day_rows = 8

    people_header = day_first + day_rows + 1
    people_first = people_header + 1
    people_rows = 3

    tools_header = people_first + people_rows + 1
    tools_table_header = tools_header + 1
    tools_first = tools_table_header + 1

    names_header = tools_first + len(inputs["tools"]) + 1
    names_caption = names_header + 1

    assessor_header = names_caption + 2
    assessor_first = assessor_header + 1

    participant_header = assessor_first + inputs["assessors"] + 1
    participant_first = participant_header + 1

    return {
        "day_header": day_header,
        "day_first": day_first,
        "people_header": people_header,
        "people_first": people_first,
        "tools_header": tools_header,
        "tools_table_header": tools_table_header,
        "tools_first": tools_first,
        "names_header": names_header,
        "names_caption": names_caption,
        "assessor_header": assessor_header,
        "assessor_first": assessor_first,
        "participant_header": participant_header,
        "participant_first": participant_first,
        "last_row": participant_first + inputs["candidates"] - 1,
    }


def summary_assessor_cell(index, inputs):
    return f"{SUMMARY_SHEET}!$B${summary_layout(inputs)['assessor_first'] + index}"


def summary_participant_cell(participant, inputs):
    row = summary_layout(inputs)["participant_first"] + participant - 1
    return f"{SUMMARY_SHEET}!$B${row}"


def name_only_formula(reference):
    """The typed name, or nothing at all when the cell is still blank."""
    return f'=IF({reference}="","",{reference})'


def code_and_name_formula(code, reference):
    """'A1' on its own until a name is typed, then 'A1 - Name'."""
    return f'=IF({reference}="","{code}","{code} - "&{reference})'


def assessor_label_formula(index, inputs):
    return code_and_name_formula(assessor_code(index), summary_assessor_cell(index, inputs))


def participant_label_formula(participant, inputs):
    return code_and_name_formula(
        participant_code(participant), summary_participant_cell(participant, inputs)
    )


def participant_code(number):
    return f"P{number}"


def assessor_code(index):
    return f"A{index + 1}"


def assessor_display_name(index, assessor_names):
    name = assessor_names[index].strip()
    return f"{assessor_code(index)} - {name}" if name else assessor_code(index)


def assessor_fill(index):
    return PatternFill("solid", fgColor=ASSESSOR_COLORS[index % len(ASSESSOR_COLORS)])


def lunch_fill():
    return PatternFill("solid", fgColor="F2F2F2")


def phase_sequence(tool):
    return [
        ("Instr", tool["instruction_slots"]),
        ("Prep", tool["preparation_slots"]),
        ("Exec", tool["execution_slots"]),
        ("Score", tool["scoring_slots"]),
    ]


def tool_total_slots(tool):
    return sum(duration for _, duration in phase_sequence(tool))


def phase_needs_assessor(phase_name):
    return phase_name in ("Exec", "Score")


def paired_assessor_index(index, assessor_count):
    if assessor_count % 2 == 0:
        return index + 1 if index % 2 == 0 else index - 1

    if assessor_count == 1:
        return index

    trio_start = assessor_count - 3

    if index < trio_start:
        return index + 1 if index % 2 == 0 else index - 1

    trio_position = index - trio_start
    return trio_start + ((trio_position + 1) % 3)


def create_groups(candidate_count, assessor_count):
    groups = []
    candidate_number = 1
    group_index = 0

    while candidate_number <= candidate_count:
        group_size = min(assessor_count, candidate_count - candidate_number + 1)
        members = list(range(candidate_number, candidate_number + group_size))
        primary_assessor = group_index % assessor_count

        groups.append({
            "name": f"G{group_index + 1}",
            "index": group_index,
            "members": members,
            "primary_assessor": primary_assessor,
            "secondary_assessor": paired_assessor_index(primary_assessor, assessor_count),
            "ready_slot": 0,
            "next_tool_index": 0,
            "tool_order": [],
            "lunch_days": set(),
        })

        candidate_number += group_size
        group_index += 1

    return groups


def rotate_tools_for_groups(groups, tools, rotations=None, group_orders=None):
    # group_orders gives each group its own ordering of the tools. Rotations of
    # a single shared order cannot express schedules where, say, every group
    # ends on the BEI but reaches it by different routes — which is exactly how
    # these days are built by hand, so the orders are searched independently.
    if group_orders is not None:
        for index, group in enumerate(groups):
            order = group_orders[index % len(group_orders)]
            group["tool_order"] = [tools[position] for position in order]
        return

    for index, group in enumerate(groups):
        rotation = rotations[index] % len(tools) if rotations is not None else index % len(tools)
        group["tool_order"] = tools[rotation:] + tools[:rotation]


def participant_assessor_pair(participant, assessor_count):
    primary = (participant - 1) % assessor_count
    secondary = paired_assessor_index(primary, assessor_count)
    return primary, secondary


def assigned_assessor_for_participant(participant, tool, assessor_count):
    primary, secondary = participant_assessor_pair(participant, assessor_count)
    return primary if tool["index"] % 2 == 0 else secondary


def same_assessor_all_day(inputs):
    """Whether each participant stays with one assessor for every tool.

    Always true at 1:1, and optional at any other ratio. When it is off, the
    primary/secondary mapping below applies exactly as it always has.
    """
    return bool(inputs.get("same_assessor"))


def group_assessor_assignments(group, tool, inputs):
    if same_assessor_all_day(inputs):
        return {
            participant: participant_assessor_pair(participant, inputs["assessors"])[0]
            for participant in group["members"]
        }

    # Manual override: if the user named the tools the SECONDARY assessor runs,
    # honour that (this tool -> secondary if listed, else primary). When no list
    # is provided, fall back to the existing automatic rotation untouched.
    secondary_tools = inputs.get("secondary_tools")
    assessor_count = inputs["assessors"]
    assignments = {}

    for participant in group["members"]:
        if secondary_tools:
            primary, secondary = participant_assessor_pair(participant, assessor_count)
            assignments[participant] = secondary if tool["name"] in secondary_tools else primary
        else:
            assignments[participant] = assigned_assessor_for_participant(
                participant, tool, assessor_count
            )

    return assignments


def day_index(slot, inputs):
    return slot // inputs["slots_per_day"]


def local_slot(slot, inputs):
    return slot % inputs["slots_per_day"]


def day_start_slot(day, inputs):
    return day * inputs["slots_per_day"]


def day_end_slot(day, inputs):
    return day_start_slot(day, inputs) + inputs["slots_per_day"]


def minute_for_slot(slot, inputs):
    return inputs["start_minute"] + local_slot(slot, inputs) * SLOT_MINUTES


def time_text_from_minute(minute):
    return f"{minute // 60:02d}:{minute % 60:02d}"


def format_time(inputs, slot, include_day=False):
    label = time_text_from_minute(minute_for_slot(slot, inputs))
    return f"Day {day_index(slot, inputs) + 1} {label}" if include_day else label


def format_boundary_time(inputs, slot, include_day=False):
    if slot > 0 and slot % inputs["slots_per_day"] == 0:
        boundary_day = slot // inputs["slots_per_day"] - 1
        label = time_text_from_minute(inputs["end_minute"])
        return f"Day {boundary_day + 1} {label}" if include_day else label
    return format_time(inputs, slot, include_day)


def format_time_range(inputs, slot, include_day=False):
    start_label = time_text_from_minute(minute_for_slot(slot, inputs))
    end_label = time_text_from_minute(minute_for_slot(slot, inputs) + SLOT_MINUTES)
    if include_day:
        return f"Day {day_index(slot, inputs) + 1} {start_label}-{end_label}"
    return f"{start_label}-{end_label}"


def assessment_slots_per_day(inputs):
    # Slots available for tools + lunch, i.e. up to End Time. Integration runs
    # after End Time, so the full rendered day can be longer than this.
    return inputs.get("assessment_slots_per_day", inputs["slots_per_day"])


def assessment_slots_with_grace(inputs):
    # Spilling a whole extra day for one tool that overruns by half an hour is
    # worse than letting it run a little past End Time into the integration
    # slot, so a fixed grace is allowed before work rolls to the next day.
    grace = round_up_to_slots(OVERRUN_GRACE_MINUTES)
    return min(assessment_slots_per_day(inputs) + grace, inputs["slots_per_day"])


def normalize_start_slot(slot, total_slots, inputs):
    if local_slot(slot, inputs) + total_slots > assessment_slots_with_grace(inputs):
        return day_start_slot(day_index(slot, inputs) + 1, inputs)
    return slot


def lunch_window_text(inputs=None):
    if inputs is not None:
        start = lunch_window_start_minute(inputs)
        end = lunch_window_end_minute(inputs)
    else:
        start, end = LUNCH_WINDOW_START_MINUTE, LUNCH_WINDOW_END_MINUTE
    return f"{time_text_from_minute(start)}-{time_text_from_minute(end)}"


def lunch_window_start_minute(inputs):
    return inputs.get("lunch_window_start_minute", LUNCH_WINDOW_START_MINUTE)


def lunch_window_end_minute(inputs):
    return inputs.get("lunch_window_end_minute", LUNCH_WINDOW_END_MINUTE)


def lunch_window_slot_range(day, inputs):
    if not LUNCH_ENABLED:
        return None

    window_start = max(inputs["start_minute"], lunch_window_start_minute(inputs))
    window_end = min(inputs["end_minute"], lunch_window_end_minute(inputs))

    if window_end - window_start < LUNCH_MINUTES:
        return None

    start_local = int(math.ceil((window_start - inputs["start_minute"]) / SLOT_MINUTES))
    end_local = int(math.floor((window_end - inputs["start_minute"]) / SLOT_MINUTES))

    earliest_start = day_start_slot(day, inputs) + start_local
    latest_start = day_start_slot(day, inputs) + end_local - lunch_slots()

    if earliest_start > latest_start:
        return None

    return earliest_start, latest_start


def lunch_target_slot(day, inputs):
    # Used to decide WHEN a group must break for lunch before starting another
    # tool. That decision wants the middle of the window; where the lunch is
    # actually placed is handled separately (earliest free slot, or the slot the
    # search asked for), so compaction is not affected by this.
    window = lunch_window_slot_range(day, inputs)
    if window is None:
        raise ValueError(f"No {LUNCH_MINUTES}-minute lunch window exists on Day {day + 1}.")

    earliest_start, latest_start = window
    return round((earliest_start + latest_start) / 2)


def lunch_target_text(inputs):
    start = lunch_target_slot(0, inputs)
    end = start + lunch_slots()
    return f"{format_time(inputs, start)}-{format_boundary_time(inputs, end)}"


def group_lunch_preference(group, inputs):
    """Preferred lunch start slot for a group, if the search picked one."""
    preferences = inputs.get("lunch_preferences")
    if not preferences:
        return None
    return preferences.get(group["index"])


def lunch_start_candidates(day, inputs, earliest=None, latest=None, preferred=None):
    window = lunch_window_slot_range(day, inputs)
    if window is None:
        return []

    window_earliest, window_latest = window
    min_start = max(window_earliest, earliest if earliest is not None else window_earliest)
    max_start = min(window_latest, latest if latest is not None else window_latest)

    if min_start > max_start:
        return []

    options = list(range(min_start, max_start + 1))

    if preferred is not None:
        # Sit as close to the group's chosen lunch slot as the day allows. This
        # is what lets one group eat while another works, instead of everyone
        # taking the same earliest slot and wasting the assessors' free half
        # hour.
        target = day_start_slot(day, inputs) + local_slot(preferred, inputs)
        return sorted(options, key=lambda slot: (abs(slot - target), slot))

    # Earliest first: lunch should soak up idle time that is already there
    # rather than sitting in the middle of the window with a gap in front of it.
    return options


def group_is_free_for_lunch(schedule, group, start_slot):
    for slot in range(start_slot, start_slot + lunch_slots()):
        for candidate in group["members"]:
            if schedule[candidate].get(slot):
                return False
    return True


def place_group_lunch(schedule, group, start_slot, inputs):
    day = day_index(start_slot, inputs)
    window = lunch_window_slot_range(day, inputs)

    if window is None:
        raise ValueError(f"No lunch window exists on Day {day + 1}.")

    earliest, latest = window
    if not earliest <= start_slot <= latest:
        raise ValueError(f"Lunch for {group['name']} must start inside {lunch_window_text(inputs)}.")

    if not group_is_free_for_lunch(schedule, group, start_slot):
        raise ValueError(f"Lunch for {group['name']} overlaps another activity.")

    for slot in range(start_slot, start_slot + lunch_slots()):
        for candidate in group["members"]:
            schedule[candidate][slot] = "Lunch"

    group["lunch_days"].add(day)
    group["ready_slot"] = max(group["ready_slot"], start_slot + lunch_slots())


def schedule_group_lunch_in_gap(schedule, group, gap_start, gap_end, inputs):
    if not LUNCH_ENABLED:
        return False

    if gap_start >= gap_end:
        return False

    scheduled = False
    first_day = day_index(gap_start, inputs)
    last_day = day_index(gap_end - 1, inputs)

    for day in range(first_day, last_day + 1):
        if day in group["lunch_days"]:
            continue

        earliest = max(gap_start, day_start_slot(day, inputs))
        latest = min(gap_end - lunch_slots(), day_end_slot(day, inputs) - lunch_slots())

        preferred = group_lunch_preference(group, inputs)

        for lunch_start in lunch_start_candidates(day, inputs, earliest, latest, preferred):
            if group_is_free_for_lunch(schedule, group, lunch_start):
                place_group_lunch(schedule, group, lunch_start, inputs)
                scheduled = True
                break

    return scheduled


def should_lunch_before_tool(group, tool_start, tool_end, inputs):
    if not LUNCH_ENABLED:
        return False

    day = day_index(tool_start, inputs)

    if day in group["lunch_days"]:
        return False

    window = lunch_window_slot_range(day, inputs)
    if window is None:
        raise ValueError(f"No lunch window exists on Day {day + 1}.")

    _, latest_lunch_start = window
    target = lunch_target_slot(day, inputs)

    if tool_start >= target:
        return True

    if tool_end > latest_lunch_start:
        return True

    return False


def schedule_lunch_before_next_tool(schedule, group, tool_start, inputs):
    day = day_index(tool_start, inputs)
    earliest = max(group["ready_slot"], day_start_slot(day, inputs))

    preferred = group_lunch_preference(group, inputs)

    for lunch_start in lunch_start_candidates(day, inputs, earliest, tool_start, preferred):
        if group_is_free_for_lunch(schedule, group, lunch_start):
            place_group_lunch(schedule, group, lunch_start, inputs)
            return True

    for lunch_start in lunch_start_candidates(day, inputs, earliest, None, preferred):
        if group_is_free_for_lunch(schedule, group, lunch_start):
            place_group_lunch(schedule, group, lunch_start, inputs)
            return True

    raise ValueError(f"Could not schedule required lunch for {group['name']} on Day {day + 1}.")


def group_has_work_on_day(schedule, group, day, inputs):
    for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs)):
        for candidate in group["members"]:
            value = schedule[candidate].get(slot)
            if value and value not in ("Lunch", "Integration"):
                return True
    return False


def schedule_missing_group_lunches(schedule, groups, inputs, total_days):
    if not LUNCH_ENABLED:
        return

    for day in range(total_days):
        for group in groups:
            if day in group["lunch_days"]:
                continue

            # A day the group never works on needs no lunch. Without this a
            # trailing integration-only day picked up a phantom lunch, which
            # also pushed the integration itself later.
            if not group_has_work_on_day(schedule, group, day, inputs):
                continue

            preferred = group_lunch_preference(group, inputs)

            for lunch_start in lunch_start_candidates(day, inputs, None, None, preferred):
                if group_is_free_for_lunch(schedule, group, lunch_start):
                    place_group_lunch(schedule, group, lunch_start, inputs)
                    break
            else:
                raise ValueError(f"Could not schedule lunch for {group['name']} on Day {day + 1}.")


def schedule_context(schedule, candidate_count, context_slots):
    for candidate in range(1, candidate_count + 1):
        for slot in range(context_slots):
            schedule[candidate][slot] = "Context Setting"


def assessor_has_lunch(assessor_busy, assessor, day, inputs):
    return any(
        assessor_busy[assessor].get(slot) == "Lunch"
        for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs))
    )


def assessor_has_work_on_day(assessor_busy, assessor, day, inputs):
    for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs)):
        value = assessor_busy[assessor].get(slot)
        if value and value != "Lunch":
            return True
    return False


def reserve_assessor_lunches_for_day(assessor_busy, inputs, day, assessor_lunches):
    if not LUNCH_ENABLED:
        return

    for assessor in range(inputs["assessors"]):
        if assessor_has_lunch(assessor_busy, assessor, day, inputs):
            continue

        if not assessor_has_work_on_day(assessor_busy, assessor, day, inputs):
            continue

        placed = False

        for lunch_start in lunch_start_candidates(day, inputs):
            lunch_end = lunch_start + lunch_slots()

            if all(not assessor_busy[assessor].get(slot) for slot in range(lunch_start, lunch_end)):
                for slot in range(lunch_start, lunch_end):
                    assessor_busy[assessor][slot] = "Lunch"

                assessor_lunches.append({
                    "day": day,
                    "assessor": assessor,
                    "start_slot": lunch_start,
                    "end_slot": lunch_end,
                })
                placed = True
                break

        if not placed and LUNCH_TOGETHER:
            raise ValueError(
                f"{assessor_code(assessor)} is running an exercise at the shared lunch "
                f"time on Day {day + 1}, so everyone cannot break together. Move the "
                f"lunch time, shorten it, or let groups stagger."
            )
        else:
            raise ValueError(f"Could not reserve lunch for {assessor_code(assessor)} on Day {day + 1}.")


def cutoff_slots(tool):
    # The whole tool, scoring included, must land inside the overrun buffer:
    # one predictable number a consultant can quote to a client, rather than a
    # limit on execution that scoring then quietly runs past.
    return tool_total_slots(tool)


def block_feasible(schedule, group, start_slot, tool, assignments, exec_counts, score_counts, assessor_busy, inputs):
    if normalize_start_slot(start_slot, cutoff_slots(tool), inputs) != start_slot:
        return False

    current_slot = start_slot

    for phase_name, duration_slots in phase_sequence(tool):
        for offset in range(duration_slots):
            slot = current_slot + offset

            for candidate in group["members"]:
                if schedule[candidate].get(slot):
                    return False

            if phase_needs_assessor(phase_name):
                for assessor in assignments.values():
                    if assessor_busy[assessor].get(slot):
                        return False

            if phase_name == "Exec":
                if exec_counts.get(slot, 0) + len(assignments) > inputs["assessors"]:
                    return False
                if score_counts.get(slot, 0) > 0:
                    return False

            if phase_name == "Score":
                if exec_counts.get(slot, 0) > 0:
                    return False
                if score_counts.get(slot, 0) + len(assignments) > inputs["assessors"]:
                    return False

        current_slot += duration_slots

    return True


def apply_block(
    schedule,
    schedule_assessors,
    group,
    tool,
    assignments,
    start_slot,
    exec_counts,
    score_counts,
    assessor_busy,
    summary,
    assessor_mapping,
    participant_assessors,
    inputs,
):
    current_slot = start_slot
    block_start = start_slot

    for phase_name, duration_slots in phase_sequence(tool):
        for offset in range(duration_slots):
            slot = current_slot + offset
            value = f"{tool['name']} {phase_name}"

            for candidate in group["members"]:
                schedule[candidate][slot] = value
                if phase_needs_assessor(phase_name):
                    schedule_assessors[candidate][slot] = assignments[candidate]

            if phase_needs_assessor(phase_name):
                for candidate, assessor in assignments.items():
                    assessor_busy[assessor][slot] = (
                        f"{group['name']} {participant_code(candidate)} {tool['name']} {phase_name}"
                    )

            if phase_name == "Exec":
                exec_counts[slot] += len(assignments)
            elif phase_name == "Score":
                score_counts[slot] += len(assignments)

        current_slot += duration_slots

    for candidate in group["members"]:
        assessor = assignments[candidate]
        assessor_mapping[assessor][tool["index"]].append(candidate)
        participant_assessors[candidate].add(assessor)

    include_day = current_slot > inputs["slots_per_day"]
    assessor_text = ", ".join(
        f"{participant_code(candidate)}:{assessor_display_name(assignments[candidate], inputs['assessor_names'])}"
        for candidate in group["members"]
    )

    summary.append({
        "group": group["name"],
        "members": ", ".join(participant_code(member) for member in group["members"]),
        "tool": tool["name"],
        "assessor": assessor_text,
        "start": format_time(inputs, block_start, include_day),
        "end": format_boundary_time(inputs, current_slot, include_day),
    })

    group["ready_slot"] = current_slot
    group["next_tool_index"] += 1


def current_max_slot(schedule, default=0):
    max_slot = default
    for slots in schedule.values():
        if slots:
            max_slot = max(max_slot, max(slots) + 1)
    return max_slot


def total_days_for_slot_count(max_slot, inputs):
    return max(1, math.ceil(max_slot / inputs["slots_per_day"]))


def ordered_groups_for_scheduling(groups, inputs):
    order = inputs.get("group_priority_order")
    mode = inputs.get("group_priority_mode", "ready")

    if order is None:
        rank = {group["index"]: group["index"] for group in groups}
    else:
        rank = {group_index: position for position, group_index in enumerate(order)}

    if mode == "priority":
        return sorted(groups, key=lambda group: (rank.get(group["index"], group["index"]), group["ready_slot"], group["index"]))

    return sorted(groups, key=lambda group: (group["ready_slot"], rank.get(group["index"], group["index"]), group["index"]))


def build_schedule(inputs):
    schedule = defaultdict(dict)
    schedule_assessors = defaultdict(dict)
    exec_counts = defaultdict(int)
    score_counts = defaultdict(int)
    assessor_busy = defaultdict(dict)
    summary = []
    warnings = set()

    tools = inputs["tools"]
    assessor_mapping = {
        assessor_index: {tool["index"]: [] for tool in tools}
        for assessor_index in range(inputs["assessors"])
    }
    participant_assessors = defaultdict(set)
    assessor_lunches = []

    schedule_context(schedule, inputs["candidates"], inputs["context_slots"])

    groups = create_groups(inputs["candidates"], inputs["assessors"])
    rotate_tools_for_groups(groups, tools, inputs.get("group_rotations"), inputs.get("group_tool_orders"))

    for group in groups:
        group["ready_slot"] = inputs["context_slots"]

    for tool in tools:
        if tool_total_slots(tool) > assessment_slots_per_day(inputs):
            raise ValueError(f"{tool['name']} is longer than one DC day.")

    # Assessor lunches are NOT reserved up front. Pinning them to the start of the
    # window before any tool is placed built a wall across the morning: every
    # execution that would touch that band was rejected, and whichever group was
    # third in line got pushed past it -- the three-hour wait. Assessors take
    # lunch after the tools are placed, in whatever window gap the day leaves,
    # which is how these schedules are built by hand.

    while any(group["next_tool_index"] < len(tools) for group in groups):
        for group in ordered_groups_for_scheduling(groups, inputs):
            if group["next_tool_index"] >= len(tools):
                continue

            while group["next_tool_index"] < len(tools):
                tool = group["tool_order"][group["next_tool_index"]]
                assignments = group_assessor_assignments(group, tool, inputs)
                total_slots = tool_total_slots(tool)
                start_slot = group["ready_slot"]
                search_limit = start_slot + inputs["slots_per_day"] * 30

                while True:
                    start_slot = normalize_start_slot(start_slot, cutoff_slots(tool), inputs)

                    if start_slot > search_limit:
                        raise ValueError(f"Could not schedule {group['name']} for {tool['name']} within 30 DC days.")

                    if block_feasible(
                        schedule,
                        group,
                        start_slot,
                        tool,
                        assignments,
                        exec_counts,
                        score_counts,
                        assessor_busy,
                        inputs,
                    ):
                        break

                    start_slot += 1

                if group["ready_slot"] < start_slot:
                    lunch_scheduled = schedule_group_lunch_in_gap(schedule, group, group["ready_slot"], start_slot, inputs)
                    if lunch_scheduled and group["ready_slot"] > start_slot:
                        continue

                tool_end = start_slot + total_slots

                if should_lunch_before_tool(group, start_slot, tool_end, inputs):
                    schedule_lunch_before_next_tool(schedule, group, start_slot, inputs)
                    continue

                apply_block(
                    schedule,
                    schedule_assessors,
                    group,
                    tool,
                    assignments,
                    start_slot,
                    exec_counts,
                    score_counts,
                    assessor_busy,
                    summary,
                    assessor_mapping,
                    participant_assessors,
                    inputs,
                )
                break

    max_slot = current_max_slot(schedule, inputs["context_slots"])
    total_days = total_days_for_slot_count(max_slot, inputs)

    schedule_missing_group_lunches(schedule, groups, inputs, total_days)

    max_slot = current_max_slot(schedule, inputs["context_slots"])
    total_days = total_days_for_slot_count(max_slot, inputs)

    for day in range(total_days):
        reserve_assessor_lunches_for_day(assessor_busy, inputs, day, assessor_lunches)

    # Optional integration block: a single all-hands session that runs straight
    # after the assessments. End Time bounds only the assessments, so integration
    # extends the same day past End Time rather than rolling onto a new day.
    integration_slots = round_up_to_slots(inputs.get("integration_minutes", 0))
    if integration_slots > 0:
        integration_start = max_slot
        for slot in range(integration_start, integration_start + integration_slots):
            for candidate in range(1, inputs["candidates"] + 1):
                schedule[candidate][slot] = "Integration"
        max_slot = integration_start + integration_slots
        total_days = total_days_for_slot_count(max_slot, inputs)

    return {
        "schedule": schedule,
        "schedule_assessors": schedule_assessors,
        "groups": groups,
        "summary": summary,
        "exec_counts": exec_counts,
        "score_counts": score_counts,
        "assessor_busy": assessor_busy,
        "assessor_mapping": assessor_mapping,
        "participant_assessors": participant_assessors,
        "assessor_lunches": assessor_lunches,
        "warnings": sorted(warnings),
        "max_slot": max_slot,
        "total_days": total_days,
    }


def quality_check_schedule(result, inputs):
    errors = []

    for slot in set(result["exec_counts"].keys()) | set(result["score_counts"].keys()):
        if result["exec_counts"][slot] > inputs["assessors"]:
            errors.append(f"Too many executions at {format_time_range(inputs, slot, True)}.")

        if result["score_counts"][slot] > inputs["assessors"]:
            errors.append(f"Too many scorings at {format_time_range(inputs, slot, True)}.")

        if result["exec_counts"][slot] and result["score_counts"][slot]:
            errors.append(f"Execution and scoring overlap at {format_time_range(inputs, slot, True)}.")

    for participant in range(1, inputs["candidates"] + 1):
        # Two assessors is the rule, but a single exercise, or a manual mapping
        # that hands every exercise to one side, can only ever involve one.
        expected = len({
            group_assessor_assignments({"members": [participant]}, tool, inputs)[participant]
            for tool in inputs["tools"]
        })
        actual = len(result["participant_assessors"][participant])
        if actual != expected:
            errors.append(f"{participant_code(participant)} has {actual} assessor(s), expected {expected}.")

    def group_works_on_day(group, day):
        for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs)):
            for candidate in group["members"]:
                value = result["schedule"][candidate].get(slot)
                if value and value not in ("Lunch", "Integration"):
                    return True
        return False

    def assessor_works_on_day(assessor, day):
        for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs)):
            value = result["assessor_busy"][assessor].get(slot)
            if value and value != "Lunch":
                return True
        return False

    for group in result["groups"]:
        for day in range(result["total_days"]):
            if not group_works_on_day(group, day):
                continue

            lunch_count = 0

            for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs)):
                values = {result["schedule"][candidate].get(slot) for candidate in group["members"]}
                if values == {"Lunch"}:
                    lunch_count += 1

            if lunch_count != lunch_slots():
                errors.append(
                    f"{group['name']} has {slots_to_minutes(lunch_count)} lunch minutes "
                    f"on Day {day + 1}, expected {LUNCH_MINUTES}."
                )

    for assessor in range(inputs["assessors"]):
        for day in range(result["total_days"]):
            if not assessor_works_on_day(assessor, day):
                continue

            lunch_count = sum(
                1
                for slot in range(day_start_slot(day, inputs), day_end_slot(day, inputs))
                if result["assessor_busy"][assessor].get(slot) == "Lunch"
            )

            if lunch_count != lunch_slots():
                errors.append(
                    f"{assessor_code(assessor)} has {slots_to_minutes(lunch_count)} lunch minutes "
                    f"on Day {day + 1}, expected {LUNCH_MINUTES}."
                )

    return errors


def validate_schedule(result, inputs):
    errors = quality_check_schedule(result, inputs)
    if errors:
        raise ValueError("Schedule failed quality checks:\n" + "\n".join(f"- {error}" for error in errors))


def participant_display_name(participant, inputs):
    name = inputs["participant_names"][participant - 1].strip()
    return f"{participant_code(participant)} - {name}" if name else participant_code(participant)


def participant_clock_text(minute):
    hour = minute // 60
    minute_value = minute % 60
    suffix = "am" if hour < 12 else "pm"
    display_hour = hour % 12 or 12
    return f"{display_hour}:{minute_value:02d}{suffix}"


def participant_time_range(inputs, start_slot, end_slot):
    start = participant_clock_text(minute_for_slot(start_slot, inputs))

    if end_slot > 0 and end_slot % inputs["slots_per_day"] == 0:
        end_minute = inputs["end_minute"]
    else:
        end_minute = minute_for_slot(end_slot, inputs)

    end = participant_clock_text(end_minute)
    return f"{start} - {end}"


def participant_activity_text(value):
    if value in (None, "", "Lunch"):
        return "Break"

    if not isinstance(value, str):
        return value

    if value.endswith(" Score"):
        return "Break"

    replacements = {
        " Instr": " Instructions",
        " Prep": " Preparation",
        " Exec": " Execution",
    }

    for old, new in replacements.items():
        if value.endswith(old):
            return value[:-len(old)] + new

    return value


def last_participant_slot(result, max_slot, candidates):
    """The slot the day ends on for participants, i.e. before integration.

    Integration is an assessor-only session and must not appear on anything a
    participant sees, so participant-facing sheets stop where the assessments
    (and any lunch) stop. The trailing integration block is trimmed by value
    rather than by arithmetic, so it works whichever engine built the schedule.
    """
    while max_slot > 0 and all(
        result["schedule"][candidate].get(max_slot - 1) == "Integration"
        for candidate in candidates
    ):
        max_slot -= 1

    return max_slot


def write_compact_participant_sheet(ws, inputs, result, participant):
    dark_blue = PatternFill("solid", fgColor="002060")
    green = PatternFill("solid", fgColor="A9D18E")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws["A1"] = "Development Centre"

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)
    ws["A2"] = participant_label_formula(participant, inputs)

    ws["A3"] = "Time"
    ws["B3"] = "Activity"

    for cell in (ws["A1"], ws["A2"], ws["A3"], ws["B3"]):
        cell.font = Font(name=FONT_NAME, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws["A1"].fill = dark_blue
    ws["A1"].font = Font(name=FONT_NAME, color="FFFFFF", bold=True)
    ws["A3"].fill = green
    ws["B3"].fill = green

    row = 4
    schedule = result["schedule"][participant]
    max_slot = last_participant_slot(result, result["max_slot"], [participant])
    start_slot = 0
    current_value = participant_activity_text(schedule.get(0, ""))

    for slot in range(1, max_slot + 1):
        value = participant_activity_text(schedule.get(slot, "")) if slot < max_slot else None

        if value != current_value:
            # The block that trails the participant's last exercise is not a
            # break - their assessors still have scoring and the other groups
            # are still running, but this participant is finished. Saying
            # "Break" until the day's end reads as "wait here".
            finished = slot == max_slot and current_value == "Break"

            if finished:
                label = participant_clock_text(minute_for_slot(start_slot, inputs))
                ws.cell(row=row, column=1, value=label)
                ws.cell(row=row, column=2, value="End of day")
            else:
                ws.cell(row=row, column=1, value=participant_time_range(inputs, start_slot, slot))
                ws.cell(row=row, column=2, value=current_value)

            for column in range(1, 3):
                cell = ws.cell(row=row, column=column)
                cell.font = Font(name=FONT_NAME)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border

            row += 1
            start_slot = slot
            current_value = value

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 38

    for row_number in range(1, row):
        ws.row_dimensions[row_number].height = 24

    ws.sheet_view.showGridLines = False


def write_schedule_sheet(workbook, inputs, result, sheet_title="Assessor Schedule", hide_score=False, participant_filter=None):
    ws = workbook.create_sheet(sheet_title)
    ws.title = sheet_title
    ws.sheet_view.showGridLines = False

    if participant_filter is not None:
        write_compact_participant_sheet(ws, inputs, result, participant_filter)
        return

    if participant_filter is not None:
        display_candidates = [participant_filter]
    else:
        display_candidates = list(range(1, inputs["candidates"] + 1))

    schedule_column_count = len(display_candidates) + 1
    time_repeat_column = schedule_column_count + 1
    mapping_start_column = schedule_column_count + 3
    mapping_column_count = len(inputs["tools"]) + 3
    mapping_end_column = mapping_start_column + mapping_column_count - 1

    show_assessor_mapping = sheet_title == "Assessor Schedule" and participant_filter is None
    show_participant_table = participant_filter is None

    if show_assessor_mapping:
        used_max_column = mapping_end_column
    elif show_participant_table:
        used_max_column = mapping_start_column + 1
    else:
        used_max_column = time_repeat_column

    max_slot = result["max_slot"]
    if hide_score:
        max_slot = last_participant_slot(result, max_slot, display_candidates)
    include_day = result["total_days"] > 1

    participant_table_start_row = 3 + inputs["assessors"] + 2
    participant_table_end_row = participant_table_start_row + inputs["candidates"]
    used_max_row = max(max_slot + 3, participant_table_end_row if show_participant_table else max_slot + 3)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=used_max_column)
    ws["A1"] = "DC Schedule"

    tool_names = ", ".join(tool["name"] for tool in inputs["tools"])
    integration_minutes = inputs.get("integration_minutes", 0)
    # Integration is an assessor-only session, so it is never named on a
    # participant-facing sheet.
    if integration_minutes and not hide_score:
        integration_text = f"Integration: {integration_minutes} min after End | "
    else:
        integration_text = ""

    if not LUNCH_ENABLED:
        lunch_text = "Lunch: none | "
    elif LUNCH_TOGETHER:
        start = time_text_from_minute(lunch_window_start_minute(inputs))
        lunch_text = f"Lunch: {LUNCH_MINUTES} min, all together at {start} | "
    else:
        lunch_text = (
            f"Lunch: {LUNCH_MINUTES} min | "
            f"Lunch Window: {lunch_window_text(inputs)} | "
            f"Ideal Lunch: {lunch_target_text(inputs)} | "
        )

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=used_max_column)
    ws["A2"] = (
        f"Start: {inputs['start_time'].strftime('%H:%M')} | "
        f"Assessments End: {inputs['end_time'].strftime('%H:%M')} | "
        f"Candidates: {inputs['candidates']} | "
        f"Assessors: {inputs['assessors']} | "
        f"{lunch_text}"
        f"{integration_text}"
        f"Tools: {tool_names}"
    )

    ws.cell(row=3, column=1, value="Time")
    for column, candidate in enumerate(display_candidates, start=2):
        ws.cell(row=3, column=column, value=participant_label_formula(candidate, inputs))
    ws.cell(row=3, column=time_repeat_column, value="Time")

    for slot in range(max_slot):
        row = slot + 4
        time_label = format_time_range(inputs, slot, include_day)
        ws.cell(row=row, column=1, value=time_label)
        ws.cell(row=row, column=time_repeat_column, value=time_label)

        for column, candidate in enumerate(display_candidates, start=2):
            value = result["schedule"][candidate].get(slot, "")
            cell = ws.cell(row=row, column=column)

            if hide_score and isinstance(value, str) and value.endswith(" Score"):
                cell.value = ""
            else:
                cell.value = value

            if value == "Lunch":
                cell.fill = lunch_fill()
            elif isinstance(value, str) and value.endswith(" Score") and not hide_score:
                cell.fill = PatternFill("solid", fgColor="BFBFBF")
            elif isinstance(value, str) and value.endswith(" Exec") and slot in result["schedule_assessors"][candidate]:
                cell.fill = assessor_fill(result["schedule_assessors"][candidate][slot])

    if show_assessor_mapping:
        write_mapping_box(ws, inputs, result, 3, mapping_start_column)

    if show_participant_table:
        write_participant_table(ws, inputs, participant_table_start_row, mapping_start_column)

    format_schedule_sheet(ws, display_candidates, max_slot, used_max_column, used_max_row, time_repeat_column)

    if show_assessor_mapping:
        format_mapping_box(ws, inputs, 3, mapping_start_column)

    if show_participant_table:
        format_participant_table(ws, inputs, participant_table_start_row, mapping_start_column)

    merge_repeated_activities(ws, display_candidates, max_slot)


def write_mapping_box(ws, inputs, result, start_row, start_column):
    headers = ["A.NO", "Assessor Name", "Room Name"] + [tool["name"] for tool in inputs["tools"]]

    for offset, header in enumerate(headers):
        ws.cell(row=start_row, column=start_column + offset, value=header)

    for assessor_index in range(inputs["assessors"]):
        row = start_row + assessor_index + 1
        ws.cell(row=row, column=start_column, value=assessor_code(assessor_index))
        ws.cell(
            row=row,
            column=start_column + 1,
            value=name_only_formula(summary_assessor_cell(assessor_index, inputs)),
        )
        # Room is decided on the day, so it is left for someone to write in.
        ws.cell(row=row, column=start_column + 2, value="")

        for tool in inputs["tools"]:
            participants = sorted(set(result["assessor_mapping"][assessor_index][tool["index"]]))
            ws.cell(
                row=row,
                column=start_column + 3 + tool["index"],
                value=",".join(str(participant) for participant in participants),
            )


def write_participant_table(ws, inputs, start_row, start_column):
    ws.cell(row=start_row, column=start_column, value="P.NO")
    ws.cell(row=start_row, column=start_column + 1, value="Participant Name")

    for participant in range(1, inputs["candidates"] + 1):
        row = start_row + participant
        ws.cell(row=row, column=start_column, value=participant_code(participant))
        ws.cell(
            row=row,
            column=start_column + 1,
            value=name_only_formula(summary_participant_cell(participant, inputs)),
        )


def format_schedule_sheet(ws, display_candidates, max_slot, used_max_column, used_max_row, time_repeat_column):
    dark_blue = PatternFill("solid", fgColor="1F4E78")
    light_blue = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"].fill = dark_blue
    ws["A1"].font = Font(name=FONT_NAME, color="FFFFFF", bold=True, size=16)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws["A2"].font = Font(name=FONT_NAME, bold=True)
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    schedule_max_column = len(display_candidates) + 1

    for row in (1, 2):
        for column in range(1, used_max_column + 1):
            ws.cell(row=row, column=column).border = border

    for column in list(range(1, schedule_max_column + 1)) + [time_repeat_column]:
        cell = ws.cell(row=3, column=column)
        cell.fill = light_blue
        cell.font = Font(name=FONT_NAME, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row in range(4, max_slot + 4):
        for column in list(range(1, schedule_max_column + 1)) + [time_repeat_column]:
            cell = ws.cell(row=row, column=column)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            if column in (1, time_repeat_column):
                cell.border = border

    ws.column_dimensions["A"].width = 20
    for column in range(2, schedule_max_column + 1):
        ws.column_dimensions[get_column_letter(column)].width = 18
    ws.column_dimensions[get_column_letter(time_repeat_column)].width = 20

    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 42
    ws.row_dimensions[3].height = 22

    for row in range(4, used_max_row + 1):
        ws.row_dimensions[row].height = 24

    ws.freeze_panes = "A4"


def format_mapping_box(ws, inputs, start_row, start_column):
    header_fill = PatternFill("solid", fgColor="5B6770")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    column_count = len(inputs["tools"]) + 3

    for offset in range(column_count):
        cell = ws.cell(row=start_row, column=start_column + offset)
        cell.fill = header_fill
        cell.font = Font(name=FONT_NAME, color="FFFFFF", bold=True)
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for assessor_index in range(inputs["assessors"]):
        row = start_row + assessor_index + 1
        for offset in range(column_count):
            cell = ws.cell(row=row, column=start_column + offset)
            cell.fill = assessor_fill(assessor_index)
            cell.font = Font(name=FONT_NAME, bold=True)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    widths = [10, 26, 18] + [24] * len(inputs["tools"])
    for offset, width in enumerate(widths):
        ws.column_dimensions[get_column_letter(start_column + offset)].width = width


def format_participant_table(ws, inputs, start_row, start_column):
    header_fill = PatternFill("solid", fgColor="5B6770")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for offset in range(2):
        cell = ws.cell(row=start_row, column=start_column + offset)
        cell.fill = header_fill
        cell.font = Font(name=FONT_NAME, color="FFFFFF", bold=True)
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in range(start_row + 1, start_row + inputs["candidates"] + 1):
        for offset in range(2):
            cell = ws.cell(row=row, column=start_column + offset)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if offset == 0:
                cell.font = Font(name=FONT_NAME, bold=True)


def merge_repeated_activities(ws, display_candidates, max_slot):
    first_row = 4
    last_row = max_slot + 3
    thin = Side(style="thin", color="808080")
    activity_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for column in range(2, len(display_candidates) + 2):
        merge_start = first_row
        current_value = ws.cell(row=merge_start, column=column).value

        for row in range(first_row + 1, last_row + 2):
            next_value = ws.cell(row=row, column=column).value if row <= last_row else None

            if next_value != current_value:
                if current_value not in (None, ""):
                    for border_row in range(merge_start, row):
                        ws.cell(row=border_row, column=column).border = activity_border

                    if row - merge_start > 1:
                        ws.merge_cells(
                            start_row=merge_start,
                            start_column=column,
                            end_row=row - 1,
                            end_column=column,
                        )

                    ws.cell(row=merge_start, column=column).alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True,
                    )

                merge_start = row
                current_value = next_value


def write_summary_sheet(workbook, inputs, result):
    ws = workbook.create_sheet("Group Summary")
    ws.sheet_view.showGridLines = False
    headers = ["Group", "Members", "Tool", "Assessor", "Start", "End"]

    for column, header in enumerate(headers, start=1):
        ws.cell(row=1, column=column, value=header)

    for row, item in enumerate(result["summary"], start=2):
        ws.cell(row=row, column=1, value=item["group"])
        ws.cell(row=row, column=2, value=item["members"])
        ws.cell(row=row, column=3, value=item["tool"])
        ws.cell(row=row, column=4, value=item["assessor"])
        ws.cell(row=row, column=5, value=item["start"])
        ws.cell(row=row, column=6, value=item["end"])

    format_table_sheet(ws, len(result["summary"]) + 1, len(headers))


def write_assessor_lunch_sheet(workbook, inputs, result):
    ws = workbook.create_sheet("Assessor Lunches")
    ws.sheet_view.showGridLines = False
    headers = ["Day", "Assessor", "Lunch Start", "Lunch End"]

    for column, header in enumerate(headers, start=1):
        ws.cell(row=1, column=column, value=header)

    lunches = sorted(result["assessor_lunches"], key=lambda item: (item["day"], item["assessor"]))

    for row, item in enumerate(lunches, start=2):
        include_day = result["total_days"] > 1
        ws.cell(row=row, column=1, value=f"Day {item['day'] + 1}")
        ws.cell(row=row, column=2, value=assessor_label_formula(item["assessor"], inputs))
        ws.cell(row=row, column=3, value=format_time(inputs, item["start_slot"], include_day))
        ws.cell(row=row, column=4, value=format_boundary_time(inputs, item["end_slot"], include_day))

    format_table_sheet(ws, len(lunches) + 1, len(headers))
    ws.column_dimensions["B"].width = 28


def format_table_sheet(ws, max_row, max_column):
    light_blue = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for column in range(1, max_column + 1):
        cell = ws.cell(row=1, column=column)
        cell.fill = light_blue
        cell.font = Font(name=FONT_NAME, bold=True)

    for row in range(1, max_row + 1):
        for column in range(1, max_column + 1):
            cell = ws.cell(row=row, column=column)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for column in range(1, max_column + 1):
        ws.column_dimensions[get_column_letter(column)].width = 22

    ws.freeze_panes = "A2"


def apply_workbook_template(workbook):
    for ws in workbook.worksheets:
        ws.sheet_view.showGridLines = False

        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                new_font = copy(cell.font)
                new_font.name = FONT_NAME
                cell.font = new_font


def write_summary_front_sheet(workbook, inputs, result):
    """The workbook's first page: what was scheduled, and where names go in.

    Nothing here is read back by the engine. The two name tables at the bottom
    are the single place names are entered; the rest of the workbook points at
    them, so filling one cell renames that person on every sheet.
    """
    ws = workbook.active
    ws.title = SUMMARY_SHEET
    ws.sheet_view.showGridLines = False

    layout = summary_layout(inputs)
    banner = PatternFill("solid", fgColor="1F4E78")
    section = PatternFill("solid", fgColor="5B6770")
    tint = PatternFill("solid", fgColor="D9EAF7")
    entry = PatternFill("solid", fgColor="FFF9E0")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    last_column = 6

    def put(row, column, value):
        cell = ws.cell(row=row, column=column, value=value)
        cell.font = Font(name=FONT_NAME)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        return cell

    def band(row, text, fill, color, size, height, columns=last_column):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=columns)
        cell = put(row, 1, text)
        cell.fill = fill
        cell.font = Font(name=FONT_NAME, color=color, bold=True, size=size)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = height

    def pair(row, label, value):
        left = put(row, 1, label)
        left.font = Font(name=FONT_NAME, bold=True)
        left.fill = tint
        left.border = border
        right = put(row, 2, value)
        right.border = border
        ws.row_dimensions[row].height = 20

    # Banner
    band(1, "DEVELOPMENT CENTRE  ·  SCHEDULE SUMMARY", banner, "FFFFFF", 16, 34)
    band(2, ", ".join(tool["name"] for tool in inputs["tools"]), tint, "1F4E78", 11, 22)

    # The day
    band(layout["day_header"], "THE DAY", section, "FFFFFF", 11, 22)
    include_day = result["total_days"] > 1
    if not LUNCH_ENABLED:
        lunch_value = "Not scheduled"
    elif LUNCH_TOGETHER:
        start = time_text_from_minute(lunch_window_start_minute(inputs))
        lunch_value = f"{LUNCH_MINUTES} min, everyone together at {start}"
    else:
        lunch_value = f"{LUNCH_MINUTES} min, inside {lunch_window_text(inputs)}"
    integration_minutes = inputs.get("integration_minutes", 0)
    integration_value = (
        f"{integration_minutes} min, after the assessments" if integration_minutes else "Not scheduled"
    )
    day_values = [
        ("Day starts", inputs["start_time"].strftime("%H:%M")),
        ("Assessments end", inputs["end_time"].strftime("%H:%M")),
        ("Context setting", f"{inputs.get('context_minutes', 0)} min"),
        ("Lunch", lunch_value),
        ("Integration", integration_value),
        ("Time slot size", f"{SLOT_MINUTES} min"),
        ("Days", str(result["total_days"])),
        ("Schedule ends", format_boundary_time(inputs, result["max_slot"], include_day)),
    ]
    for offset, (label, value) in enumerate(day_values):
        pair(layout["day_first"] + offset, label, value)

    # People
    band(layout["people_header"], "PEOPLE", section, "FFFFFF", 11, 22)
    ratio = inputs.get("assessor_ratio")
    assessor_value = f"{inputs['assessors']}" + (f"   (1 : {ratio})" if ratio else "")
    people_values = [
        ("Participants", str(inputs["candidates"])),
        ("Assessors", assessor_value),
        ("Groups", str(len(result["groups"]))),
    ]
    for offset, (label, value) in enumerate(people_values):
        pair(layout["people_first"] + offset, label, value)

    # Tools
    band(layout["tools_header"], "EXERCISES", section, "FFFFFF", 11, 22)
    headers = ["Exercise", "Instructions", "Preparation", "Execution", "Scoring", "Total"]
    for column, header in enumerate(headers, start=1):
        cell = put(layout["tools_table_header"], column, header)
        cell.font = Font(name=FONT_NAME, bold=True)
        cell.fill = tint
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[layout["tools_table_header"]].height = 20

    for offset, tool in enumerate(inputs["tools"]):
        row = layout["tools_first"] + offset
        minutes = [
            slots_to_minutes(tool["instruction_slots"]),
            slots_to_minutes(tool["preparation_slots"]),
            slots_to_minutes(tool["execution_slots"]),
            slots_to_minutes(tool["scoring_slots"]),
        ]
        name_cell = put(row, 1, tool["name"])
        name_cell.font = Font(name=FONT_NAME, bold=True)
        name_cell.border = border
        for column, value in enumerate(minutes + [sum(minutes)], start=2):
            cell = put(row, column, f"{value} min")
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[row].height = 20

    # Names
    band(layout["names_header"], "NAMES", section, "FFFFFF", 11, 22)
    band(
        layout["names_caption"],
        "Type names in the shaded cells below. Every sheet updates. "
        "Leave one blank to keep its code.",
        tint, "1F4E78", 10, 24,
    )

    def name_table(header_row, code_header, name_header, codes, prefilled):
        for column, header in enumerate((code_header, name_header), start=1):
            cell = put(header_row, column, header)
            cell.font = Font(name=FONT_NAME, color="FFFFFF", bold=True)
            cell.fill = section
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[header_row].height = 20

        for offset, code in enumerate(codes):
            row = header_row + 1 + offset
            code_cell = put(row, 1, code)
            code_cell.font = Font(name=FONT_NAME, bold=True)
            code_cell.border = border
            code_cell.alignment = Alignment(horizontal="center", vertical="center")
            name_cell = put(row, 2, prefilled[offset])
            name_cell.fill = entry
            name_cell.border = border
            name_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            # The only cells on this sheet anyone is meant to change. Every
            # other cell is locked once sheet protection is switched on below.
            name_cell.protection = Protection(locked=False)
            ws.row_dimensions[row].height = 20

    name_table(
        layout["assessor_header"], "A.NO", "Assessor Name",
        [assessor_code(index) for index in range(inputs["assessors"])],
        [name.strip() for name in inputs["assessor_names"]],
    )
    name_table(
        layout["participant_header"], "P.NO", "Participant Name",
        [participant_code(participant) for participant in range(1, inputs["candidates"] + 1)],
        [name.strip() for name in inputs["participant_names"]],
    )

    widths = [24, 30, 14, 14, 14, 14]
    for column, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(column)].width = width

    # Printed or saved as PDF, the page should hold the whole summary rather
    # than slicing the exercise table down the middle.
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:F{layout['last_row']}"

    # Every cell is locked by default; protecting the sheet makes that bite,
    # leaving only the shaded name cells editable. The summary is derived from
    # what was entered in the app, so editing it here would only ever make the
    # workbook disagree with the schedule beside it. No password: this stops
    # an accidental keystroke, not a determined colleague, and a password
    # nobody has been told is worse than none.
    ws.protection.sheet = True

    ws.freeze_panes = "A3"


def formula_display_values(workbook):
    """What each name formula currently evaluates to.

    Every formula cell stores two things: the formula and its last computed
    result. openpyxl has no calculation engine, so it writes the formula and
    leaves the result empty. Excel recalculates on open and fills it in, but
    a viewer that only reads the stored result - a file preview, Quick Look,
    Google Sheets, Excel Online - shows an empty cell instead of "P1". The
    formulas here have exactly two shapes, so their results can be worked out
    directly and written into the file.
    """
    summary = workbook[SUMMARY_SHEET]
    pattern = re.compile(r'^=IF\(Summary!\$B\$(\d+)="","([^"]*)",(.*)\)$')
    values = {}

    for index, worksheet in enumerate(workbook.worksheets):
        for row in worksheet.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str) or not cell.value.startswith("=IF("):
                    continue

                match = pattern.match(cell.value)
                if match is None:
                    continue

                source_row, when_blank, when_named = match.groups()
                name = (summary.cell(row=int(source_row), column=2).value or "")
                name = str(name).strip()

                if not name:
                    text = when_blank
                elif when_named.startswith('"'):
                    # '"P1 - "&Summary!$B$33' -> the literal prefix, then the name.
                    text = when_named.split('"')[1] + name
                else:
                    text = name

                values.setdefault(index, {})[cell.coordinate] = text

    return values


def write_formula_cache(path, values):
    """Store each formula's result in the saved file alongside the formula."""
    if not values:
        return

    with zipfile.ZipFile(path) as archive:
        contents = {item.filename: archive.read(item.filename) for item in archive.infolist()}

    workbook_xml = contents["xl/workbook.xml"].decode("utf-8")
    rels_xml = contents["xl/_rels/workbook.xml.rels"].decode("utf-8")
    relation_ids = re.findall(r'<sheet [^>]*r:id="([^"]+)"', workbook_xml)
    targets = dict(re.findall(r'Id="([^"]+)"[^>]*?Target="([^"]+)"', rels_xml))
    targets.update(
        {rid: target
         for target, rid in re.findall(r'Target="([^"]+)"[^>]*?Id="([^"]+)"', rels_xml)}
    )

    for index, cells in values.items():
        if index >= len(relation_ids):
            continue

        # Targets are written absolute ("/xl/worksheets/sheet2.xml") by
        # openpyxl but the format allows them relative to xl/, so handle both.
        target = targets[relation_ids[index]]
        name = target.lstrip("/") if target.startswith("/") else "xl/" + target
        if name not in contents:
            raise ValueError(f"Cannot find worksheet {name} inside {path}.")

        sheet_xml = contents[name].decode("utf-8")

        for coordinate, text in cells.items():
            escaped = (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
            cell_pattern = re.compile(
                r'<c r="%s"([^>]*)>(<f>.*?</f>)(?:<v>.*?</v>)?</c>' % coordinate, re.S
            )

            def replace(match, escaped=escaped):
                attributes = re.sub(r'\s*t="[^"]*"', "", match.group(1))
                return f'<c r="{coordinate}"{attributes} t="str">{match.group(2)}<v>{escaped}</v></c>'

            sheet_xml = cell_pattern.sub(replace, sheet_xml, count=1)

        contents[name] = sheet_xml.encode("utf-8")

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for filename, data in contents.items():
            archive.writestr(filename, data)


def create_excel(inputs, result, output_file=OUTPUT_FILE):
    validate_schedule(result, inputs)
    workbook = Workbook()

    write_summary_front_sheet(workbook, inputs, result)
    write_schedule_sheet(workbook, inputs, result, "Assessor Schedule", hide_score=False)
    write_schedule_sheet(workbook, inputs, result, "Participant Schedule", hide_score=True)

    for candidate in range(1, inputs["candidates"] + 1):
        write_schedule_sheet(
            workbook,
            inputs,
            result,
            sheet_title=participant_code(candidate),
            hide_score=True,
            participant_filter=candidate,
        )

    write_summary_sheet(workbook, inputs, result)
    if LUNCH_ENABLED:
        write_assessor_lunch_sheet(workbook, inputs, result)
    apply_workbook_template(workbook)

    display_values = formula_display_values(workbook)

    try:
        workbook.save(output_file)
    except PermissionError:
        raise PermissionError(
            f"\nCannot save '{output_file}' because the file is open in Excel.\n"
            "Please close it and run the scheduler again."
        )

    write_formula_cache(output_file, display_values)


def print_warnings(result):
    for warning in result["warnings"]:
        print(f"Warning: {warning}")


def reindex_tools(tools):
    return [{**tool, "index": index} for index, tool in enumerate(tools)]


def lunch_quality_score(result, inputs):
    # Penalise idle time sitting immediately BEFORE lunch: that is dead time the
    # lunch could have covered, and every minute of it delays the rest of the
    # day. Groups are still free to lunch at different times inside the window
    # (one can prep while another eats) — only wasted time in front of lunch is
    # charged, not the difference between groups.
    score = 0

    for group in result["groups"]:
        for day in group["lunch_days"]:
            day_start = day_start_slot(day, inputs)
            starts = []

            for slot in range(day_start, day_end_slot(day, inputs)):
                if all(result["schedule"][candidate].get(slot) == "Lunch" for candidate in group["members"]):
                    previous_is_lunch = (
                        slot > day_start
                        and all(
                            result["schedule"][candidate].get(slot - 1) == "Lunch"
                            for candidate in group["members"]
                        )
                    )

                    if not previous_is_lunch:
                        starts.append(slot)

            for start in starts:
                idle_before = 0
                slot = start - 1

                while slot > day_start and not result["schedule"][group["members"][0]].get(slot):
                    idle_before += 1
                    slot -= 1

                score += idle_before

    for lunch in result["assessor_lunches"]:
        day_start = day_start_slot(lunch["day"], inputs)
        busy = result["assessor_busy"][lunch["assessor"]]
        slot = lunch["start_slot"] - 1

        while slot > day_start and not busy.get(slot):
            score += 1
            slot -= 1

    return score


def participant_idle_scores(result, inputs):
    total_idle = 0
    before_lunch_idle = 0

    for candidate in range(1, inputs["candidates"] + 1):
        candidate_schedule = result["schedule"][candidate]

        for day in range(result["total_days"]):
            day_start = day_start_slot(day, inputs)
            day_end = day_end_slot(day, inputs)
            active_slots = [
                slot
                for slot in range(day_start, day_end)
                if candidate_schedule.get(slot) not in (None, "")
            ]

            if not active_slots:
                continue

            count_start = inputs["context_slots"] if day == 0 else day_start
            count_end = max(active_slots) + 1
            window = lunch_window_slot_range(day, inputs)
            before_lunch_cutoff = window[1] + lunch_slots() if window else count_end

            for slot in range(count_start, count_end):
                if candidate_schedule.get(slot) in (None, ""):
                    total_idle += 1
                    if slot < before_lunch_cutoff:
                        before_lunch_idle += 1

    return before_lunch_idle, total_idle


def assessor_idle_scores(result, inputs):
    # Idle = empty slots inside each assessor's working span (first activity to
    # last). Lunch counts as legitimately occupied, so it is not idle. This is the
    # term that makes the optimiser keep assessors back-to-back instead of leaving
    # gaps between an Exec/Score and the next one.
    total_idle = 0

    for assessor in range(inputs["assessors"]):
        busy = result["assessor_busy"][assessor]
        worked = [slot for slot, value in busy.items() if value and value != "Lunch"]

        if not worked:
            continue

        first, last = min(worked), max(worked)
        for slot in range(first, last + 1):
            if not busy.get(slot):
                total_idle += 1

    return total_idle


def group_start_delay_score(result, inputs):
    # How long each group waits, after context setting, before its FIRST real
    # activity. Summing raw idle treats "one group waits 3h30" the same as
    # "three groups wait 70min each", so the optimiser had no reason to prefer a
    # fair start. Squaring each wait makes one long park far more expensive than
    # several short ones, which is what pulls every group into the morning.
    worst = 0
    weighted = 0

    for group in result["groups"]:
        first_activity = None

        for candidate in group["members"]:
            candidate_schedule = result["schedule"][candidate]
            for slot, value in candidate_schedule.items():
                if not value or value in ("Lunch", "Integration", "Context Setting"):
                    continue
                if first_activity is None or slot < first_activity:
                    first_activity = slot

        if first_activity is None:
            continue

        delay = max(0, first_activity - inputs["context_slots"])
        weighted += delay * delay
        worst = max(worst, delay)

    return weighted, worst


def group_idle_gap_score(result, inputs):
    # Measures how long each GROUP is left with nothing to do — both before its
    # first activity and in any gap between activities. Scoring only the start
    # was not enough: a group can start on time and still be parked for hours
    # mid-day. Gaps are squared so one long park costs far more than several
    # short waits, which is what keeps every group engaged through the day.
    weighted = 0
    worst = 0

    for group in result["groups"]:
        occupied = set()

        for candidate in group["members"]:
            for slot, value in result["schedule"][candidate].items():
                if value and value not in ("Lunch", "Integration", "Context Setting"):
                    occupied.add(slot)

        if not occupied:
            continue

        ordered = sorted(occupied)
        gaps = [max(0, ordered[0] - inputs["context_slots"])]
        gaps += [b - a - 1 for a, b in zip(ordered, ordered[1:])]

        for gap in gaps:
            # Short waits between exercises are normal and not worth penalising.
            if gap * SLOT_MINUTES <= ACCEPTABLE_GAP_MINUTES:
                continue
            weighted += gap * gap
            worst = max(worst, gap)

    return weighted, worst


def group_start_spread(result, inputs):
    # The distance between the earliest and latest group start. This is what a
    # participant actually feels: being told to arrive at 09:30 and then waiting
    # hours while other groups work is indefensible, even if the rest of the day
    # is efficient. Gaps BETWEEN exercises are normal DC rhythm; a long wait
    # before starting at all is not, so spread is ranked ahead of gap quality.
    starts = []

    for group in result["groups"]:
        first = None

        for candidate in group["members"]:
            for slot, value in result["schedule"][candidate].items():
                if not value or value in ("Lunch", "Integration", "Context Setting"):
                    continue
                if first is None or slot < first:
                    first = slot

        if first is not None:
            starts.append(first)

    if not starts:
        return 0

    return max(starts) - min(starts)


def schedule_quality_tuple(result, inputs, end_slot_budget=None):
    before_lunch_idle, total_idle = participant_idle_scores(result, inputs)
    weighted_gap, worst_gap = group_idle_gap_score(result, inputs)
    start_spread = group_start_spread(result, inputs)

    # Order of priorities, highest first:
    #   1. never add a day just to tidy the timetable
    #   2. get every group started together — this is what participants feel
    #   3. avoid parking a group mid-day
    #   4. only then shorten the day and tighten utilisation
    # End time used to rank first, which is why a group could be left waiting
    # three hours to save a few minutes at the close of play.
    return (
        result["total_days"],
        start_spread,
        weighted_gap,
        worst_gap,
        result["max_slot"],
        assessor_idle_scores(result, inputs),
        before_lunch_idle,
        total_idle,
        lunch_quality_score(result, inputs),
    )


def group_priority_orders(group_count):
    if group_count <= 4:
        return list(permutations(range(group_count)))

    base = tuple(range(group_count))
    return [base, tuple(reversed(base))]


def lunch_offset_choices(inputs, group_count):
    """A small spread of lunch start slots each group can be asked to aim for.

    Trying every slot for every group explodes, so the window is sampled: always
    the earliest and latest usable starts, plus evenly spaced points between.
    """
    window = lunch_window_slot_range(0, inputs)
    if window is None:
        return []

    earliest, latest = window
    if latest <= earliest:
        return [earliest]

    per_group = LUNCH_REFINEMENT_LIMIT ** (1.0 / max(group_count, 1))
    count = max(2, min(int(per_group), latest - earliest + 1))
    step = (latest - earliest) / (count - 1)

    return sorted({earliest + int(round(step * index)) for index in range(count)})


def refine_lunch_placement(best_inputs, best_result, budget):
    """Try staggered lunches for the chosen structure and keep the best.

    Taking the earliest free slot makes every group lunch together, which wastes
    the half hour where the assessors are idle. Letting one group eat while
    another works is often what pulls the rest of the day forward, so lunch is
    searched rather than fixed.
    """
    groups = best_result["groups"]
    choices = lunch_offset_choices(best_inputs, len(groups))

    if len(choices) < 2:
        return best_inputs, best_result

    best_quality = schedule_quality_tuple(best_result, best_inputs, budget)

    for combo in product(choices, repeat=len(groups)):
        preferences = {index: slot for index, slot in enumerate(combo)}
        trial_inputs = {**best_inputs, "lunch_preferences": preferences}

        try:
            trial_result = build_schedule(trial_inputs)
            validate_schedule(trial_result, trial_inputs)
        except ValueError:
            continue

        quality = schedule_quality_tuple(trial_result, trial_inputs, budget)

        if quality < best_quality:
            best_quality = quality
            best_inputs = trial_inputs
            best_result = trial_result

    return best_inputs, best_result


def find_fastest_schedule(inputs):
    """Solve the day with the constraint solver, falling back to the search.

    The solver reasons about the whole day at once and can delay a tool so a
    long assessor-bound block lands better later -- the move the greedy placer
    below can never make. If OR-Tools is unavailable or the model cannot be
    solved, the original search still runs so the tool keeps working.
    """
    try:
        import solver
    except ImportError:
        solver = None

    solver_error = None

    if solver is not None and not inputs.get("force_legacy_search"):
        try:
            best_inputs, best_result = solver.solve_schedule(inputs)
            print(
                f"Solved: groups start within "
                f"{slots_to_minutes(group_start_spread(best_result, best_inputs))} minutes, "
                f"schedule ends at slot {best_result['max_slot']}."
            )
            return best_inputs, best_result
        except ValueError as error:
            solver_error = str(error)
            print(f"Solver could not fit this day ({error}); trying the legacy search.")
        except Exception as error:  # never let the solver break the tool
            print(f"Solver unavailable ({error}); using the legacy search.")

    try:
        return legacy_find_fastest_schedule(inputs)
    except ValueError as error:
        # The legacy search only ever reports that it found nothing, which says
        # none of why. The solver usually knows, so pass its reason on instead
        # of the fallback's shrug.
        if solver_error:
            raise ValueError(solver_error) from error
        raise


def legacy_find_fastest_schedule(inputs):
    tools = inputs["tools"]
    n = len(tools)
    groups = create_groups(inputs["candidates"], inputs["assessors"])
    group_count = len(groups)

    # G1 used to be pinned to rotation 0, which hid a third of the start
    # patterns. Tool index affects assessor assignment, so those really are
    # different schedules, not duplicates. Widen the search when it stays quick,
    # otherwise fall back to the pinned set so big setups don't crawl.
    priority_count = len(group_priority_orders(group_count)) * 2
    widened_total = math.factorial(n) * (n ** group_count) * priority_count

    # Each group can be given its own tool order. Rotations of one shared order
    # cannot express the schedules these days actually use — e.g. every group
    # finishing on the BEI but reaching it by different routes — so independent
    # orders are searched whenever that stays affordable, with the old rotation
    # set as the fallback for large setups.
    all_orders = list(permutations(range(n)))
    independent_total = (len(all_orders) ** group_count) * priority_count

    if independent_total <= WIDENED_SEARCH_LIMIT:
        order_combos = [list(combo) for combo in product(all_orders, repeat=group_count)]
        use_independent_orders = True
    else:
        use_independent_orders = False
        if widened_total <= WIDENED_SEARCH_LIMIT:
            order_combos = [list(combo) for combo in product(range(n), repeat=group_count)]
        else:
            order_combos = [[0] + list(combo)
                            for combo in product(range(n), repeat=max(group_count - 1, 0))]

    other_rotation_combos = order_combos
    priority_orders = group_priority_orders(group_count)
    priority_modes = ["ready", "priority"]

    # Lunch placement changes which structure works best, so the search tries
    # both a lunch taken as early as the window allows and one taken mid-window.
    # Fixing either one up front discards structures that only look good under
    # the other.
    lunch_strategies = [None]
    window = lunch_window_slot_range(0, inputs)
    if window is not None:
        earliest, latest = window
        midpoint = (earliest + latest) // 2
        if midpoint != earliest:
            lunch_strategies.append({index: midpoint for index in range(group_count)})

    base_permutations = [tuple(range(n))] if use_independent_orders else list(permutations(range(n)))

    total = (len(base_permutations) * len(other_rotation_combos) * len(priority_orders)
             * len(priority_modes) * len(lunch_strategies))
    if total > 1_000_000:
        print(f"Warning: {total:,} combinations to try. This may take several minutes.")
    else:
        print(f"Trying {total:,} combinations to find the fastest, best-utilized schedule...")

    best_inputs = None
    best_result = None
    best_quality = None

    # Pass 1: score every valid candidate and note the shortest achievable day.
    # Only the metrics and the settings that produced them are kept, so a large
    # search does not hold thousands of full schedules in memory.
    candidates = []
    shortest_end = None
    tolerance_slots = round_up_to_slots(WAIT_TOLERANCE_MINUTES) or 0

    # With independent per-group orders the outer permutation is redundant --
    # every ordering is already reachable -- so it is collapsed to keep the
    # search affordable.
    for perm_indices in base_permutations:
        perm_tools = reindex_tools([tools[index] for index in perm_indices])

        for other_rots in other_rotation_combos:
            rotations = list(other_rots)

            for priority_order in priority_orders:
                for priority_mode, lunch_strategy in product(priority_modes, lunch_strategies):
                    perm_inputs = {
                        **inputs,
                        "tools": perm_tools,
                        "group_rotations": None if use_independent_orders else rotations,
                        "group_tool_orders": rotations if use_independent_orders else None,
                        "group_priority_order": priority_order,
                        "group_priority_mode": priority_mode,
                        "lunch_preferences": lunch_strategy,
                    }

                    try:
                        result = build_schedule(perm_inputs)
                        validate_schedule(result, perm_inputs)
                    except ValueError:
                        continue

                    if shortest_end is None or result["max_slot"] < shortest_end:
                        shortest_end = result["max_slot"]

                    # Everything the final ranking needs except the budget
                    # comparison, which is only known after this pass.
                    before_lunch_idle, total_idle = participant_idle_scores(result, perm_inputs)
                    weighted_gap, worst_gap = group_idle_gap_score(result, perm_inputs)
                    metrics = (
                        result["total_days"],
                        group_start_spread(result, perm_inputs),
                        weighted_gap,
                        worst_gap,
                        result["max_slot"],
                        assessor_idle_scores(result, perm_inputs),
                        before_lunch_idle,
                        total_idle,
                        lunch_quality_score(result, perm_inputs),
                    )
                    candidates.append((result["max_slot"], metrics, perm_indices,
                                       rotations, priority_order, priority_mode,
                                       lunch_strategy))

    if not candidates:
        raise ValueError("No valid schedule found for any combination.")

    # Pass 2: rank on the metrics gathered above. Fewest days wins first, then
    # groups starting together, then mid-day gaps, and only then day length.
    budget = None
    best_choice = None

    for max_slot, metrics, perm_indices, rotations, priority_order, priority_mode, _ in candidates:
        quality = metrics

        if best_quality is None or quality < best_quality:
            best_quality = quality
            best_choice = (perm_indices, rotations, priority_order, priority_mode)

    if best_choice is None:
        raise ValueError("No valid schedule found for any combination.")

    # Lunch placement changes which structure is genuinely best, so refine the
    # strongest few rather than only the single winner found with lunch pinned
    # to its earliest slot.
    ranked = sorted(candidates, key=lambda item: item[1])[:STRUCTURE_REFINEMENT_COUNT]

    best_inputs = None
    best_result = None
    best_quality = None

    for _, _, perm_indices, rotations, priority_order, priority_mode, lunch_strategy in ranked:
        trial_inputs = {
            **inputs,
            "tools": reindex_tools([tools[index] for index in perm_indices]),
            "group_rotations": None if use_independent_orders else rotations,
            "group_tool_orders": rotations if use_independent_orders else None,
            "group_priority_order": priority_order,
            "group_priority_mode": priority_mode,
            "lunch_preferences": lunch_strategy,
        }

        try:
            trial_result = build_schedule(trial_inputs)
            validate_schedule(trial_result, trial_inputs)
        except ValueError:
            continue

        trial_inputs, trial_result = refine_lunch_placement(trial_inputs, trial_result, budget)
        quality = schedule_quality_tuple(trial_result, trial_inputs, budget)

        if best_quality is None or quality < best_quality:
            best_quality = quality
            best_inputs = trial_inputs
            best_result = trial_result

    if best_result is None:
        raise ValueError("No valid schedule found for any combination.")

    print("\nBest schedule found:")
    for group in sorted(best_result["groups"], key=lambda item: item["index"]):
        order = " -> ".join(tool["name"] for tool in group["tool_order"])
        print(f"  {group['name']}: {order}")

    before_lunch_idle, total_idle = participant_idle_scores(best_result, best_inputs)
    print(
        f"Score: ends at slot {best_result['max_slot']}, "
        f"group starts within {slots_to_minutes(group_start_spread(best_result, best_inputs))} minutes, "
        f"before-lunch idle {slots_to_minutes(before_lunch_idle)} participant-minutes, "
        f"total idle {slots_to_minutes(total_idle)} participant-minutes."
    )

    return best_inputs, best_result


def main():
    inputs = collect_inputs()
    best_inputs, result = find_fastest_schedule(inputs)
    create_excel(best_inputs, result)
    print_warnings(result)
    print(f"\nSuccess: schedule saved as {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
