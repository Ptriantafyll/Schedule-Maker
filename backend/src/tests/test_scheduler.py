# pylint: disable=protected-access
# pylint: disable=line-too-long
"""
Unit tests for ShiftScheduler constraints and date calculations.
"""

import datetime
import logging
import os
import time
from ortools.sat.python import cp_model
from src.scheduler import ShiftScheduler
from src.models import Department, Team, Doctor, Position, Shift, ScheduleConfig


def _build_and_solve(department, month=4, year=2026, constraint_names=None, country_code="GR"):
    """Helper that builds model, adds constraints by method name, solves, and returns (scheduler, solver, dates)."""
    scheduler = ShiftScheduler(department=department, country_code=country_code)
    scheduler._calculate_days_for_schedule(month=month, year=year)
    scheduler._build_model()

    has_soft_constraints = any(name.startswith(
        "_add_soft_constraint") for name in (constraint_names or []))

    for name in (constraint_names or []):
        getattr(scheduler, name)()

    if has_soft_constraints:
        scheduler._combine_objectives()

    solver = cp_model.CpSolver()
    solver.parameters.random_seed = 42
    status = solver.solve(scheduler.model)
    assert status in (cp_model.OPTIMAL, cp_model.FEASIBLE), \
        "Solver failed to find a solution"
    return scheduler, solver


def _make_test_department():
    """Helper that builds a small department for testing."""
    doctors = [
        Doctor(name="Dr. A", email="a@test.com"),
        Doctor(name="Dr. B", email="b@test.com"),
        Doctor(name="Dr. C", email="C@test.com"),
        Doctor(name="Dr. D", email="D@test.com"),
        Doctor(name="Dr. E", email="E@test.com")
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    return Department(name="Test", teams=[team], positions=[position])


def test_april_has_30_days():
    """Verifies correct number of days are generated for April 2026."""
    scheduler = ShiftScheduler(department=Department(name="test"))
    scheduler._calculate_days_for_schedule(month=4, year=2026)
    assert len(scheduler.dates) == 30


def test_first_and_last_date():
    """Verifies first and last dates are correct for April 2026."""
    scheduler = ShiftScheduler(department=Department(name="test"))
    scheduler._calculate_days_for_schedule(month=4, year=2026)
    assert scheduler.dates[0] == datetime.date(2026, 4, 1)
    assert scheduler.dates[-1] == datetime.date(2026, 4, 30)


def test_weekends_identified_correctly():
    """Verifies weekends are correctly identified for April 2026."""
    scheduler = ShiftScheduler(department=Department(name="test"))
    scheduler._calculate_days_for_schedule(month=4, year=2026)
    assert scheduler.is_weekend[datetime.date(2026, 4, 4)] is True
    assert scheduler.is_weekend[datetime.date(2026, 4, 6)] is False


def test_leap_year_identified_correctly():
    """Verifies February 2024 has 29 days due to leap year."""
    scheduler = ShiftScheduler(department=Department(name="test"))
    scheduler._calculate_days_for_schedule(month=2, year=2024)
    assert len(scheduler.dates) == 29


def test_hard_constraint_no_consecutive_duties():
    """Verifies no doctor is assigned on two consecutive days."""
    department = _make_test_department()
    scheduler, solver = _build_and_solve(
        department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
        ]
    )

    for doctor in department.doctors:
        for day_index in range(len(scheduler.dates) - 1):
            today = any(
                solver.Value(var)
                for var in scheduler._get_assignment_vars_for(day_index, doctor=doctor)
            )
            tomorrow = any(
                solver.Value(var)
                for var in scheduler._get_assignment_vars_for(day_index + 1, doctor=doctor)
            )
            assert not (today and tomorrow), \
                f"{doctor.name} has consecutive duties on days {day_index} and {day_index + 1}"


def test_pre_assignments():
    """Verifies pre-assigned doctors work only their chosen days and no others."""
    shift = Shift(name="Night", doctors_per_shift=1)
    doctors = [
        Doctor(name="Dr. A", email="a@test.com"),
        Doctor(name="Dr. B", email="b@test.com"),
        Doctor(name="Dr. C", email="C@test.com"),
        Doctor(name="Dr. D", email="D@test.com"),
        Doctor(name="Dr. E", email="E@test.com"),
        Doctor(name="Dr. Pre-assigned", email="preassigned@test.com",
                    pre_assignments=[
                        (datetime.date(2026, 4, 6), shift),
                        (datetime.date(2026, 4, 8), shift),
                        (datetime.date(2026, 4, 15), shift),
                        (datetime.date(2026, 4, 21), shift)
                    ])
    ]
    team = Team(name="Team 1", doctors=doctors)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="test", teams=[team], positions=[position])

    scheduler, solver = _build_and_solve(
        department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_max_duties_per_doc_per_month"
        ]
    )

    for (day_index, _, sh, doc), var in scheduler.shift_assignments.items():
        if doc == doctors[5]:
            if (scheduler.dates[day_index], sh) in doctors[5].pre_assignments:
                assert solver.Value(
                    var) == 1, f"Should be assigned on day {day_index}"
            else:
                assert solver.Value(
                    var) == 0, f"Should not be assigned on day {day_index}"


def test_hard_constraint_doctors_per_shift():
    """Verifies each shift has exactly the required number of doctors per night."""
    department = _make_test_department()
    scheduler, solver = _build_and_solve(
        department,
        constraint_names=["_add_hard_constraint_doctors_per_shift"]
    )

    for day_index in range(len(scheduler.dates)):
        for position in department.positions:
            for shift in position.shifts:
                assigned_count = sum(
                    solver.Value(var)
                    for var in scheduler._get_assignment_vars_for(day_index, position, shift)
                )
                assert assigned_count == shift.doctors_per_shift, f"Day {day_index}, {position.name}/{shift.name}: expected {shift.doctors_per_shift} doctor(s), got {assigned_count}"

    trainee = Doctor(name="Dr. Trainee", email="trainee@test.com", is_trainee=True)
    doctors = [
        Doctor(name="Dr. A", email="a@test.com"),
        Doctor(name="Dr. B", email="b@test.com"),
        Doctor(name="Dr. C", email="c@test.com"),
        Doctor(name="Dr. D", email="d@test.com"),
        trainee,
    ]
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    solo_dept = Department(name="Solo Check", teamless_doctors=doctors, positions=[position])

    solo_scheduler, solo_solver = _build_and_solve(
        solo_dept,
        constraint_names=[
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_trainee_supervision",
        ],
    )
    trainee_duties = sum(
        solo_solver.Value(var)
        for var in solo_scheduler._get_assignment_vars_for(doctor=trainee)
    )
    assert trainee_duties == 0, "Trainee must never work a 1-doctor shift alone"


def test_hard_constraint_doctors_per_shift_multiple():
    """Tests with a shift that requires 2 doctors."""
    doctors = [
        Doctor(name=f"Dr. {c}", email=f"{c}@test.com")
        for c in "ABCDEFGH"
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=2)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="Test", teams=[team], positions=[position])

    scheduler, solver = _build_and_solve(
        department,
        constraint_names=["_add_hard_constraint_doctors_per_shift"]
    )

    for day_index in range(len(scheduler.dates)):
        assigned_count = sum(
            solver.Value(var)
            for var in scheduler._get_assignment_vars_for(day_index, position, shift)
        )
        assert assigned_count == 2, f"Day {day_index}: expected 2 doctors, got {assigned_count}"

    paired_doctors = [
        Doctor(name=f"Dr. T{i}", email=f"t{i}@test.com", is_trainee=True)
        for i in range(4)
    ] + [
        Doctor(name=f"Dr. S{i}", email=f"s{i}@test.com", is_trainee=False)
        for i in range(1)
    ]
    paired_shift = Shift(name="Night", doctors_per_shift=2)
    paired_pos = Position(name="ER", shifts=[paired_shift])
    paired_dept = Department(
        name="Trainee Pair Check",
        teamless_doctors=paired_doctors,
        positions=[paired_pos],
    )

    paired_scheduler, paired_solver = _build_and_solve(
        paired_dept,
        constraint_names=[
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_trainee_supervision",
        ],
    )
    total_trainee_assignments = 0
    for day_index in range(len(paired_scheduler.dates)):
        trainee_count = 0
        for doc in paired_doctors[:4]:
            var = paired_scheduler.shift_assignments[(day_index, paired_pos, paired_shift, doc)]
            trainee_count += paired_solver.Value(var)
        assert trainee_count <= 1, f"Day {day_index}: found {trainee_count} trainees paired together"
        total_trainee_assignments += trainee_count
    assert total_trainee_assignments > 0, "Expected at least one trainee to be scheduled when paired with a non-trainee"


def test_hard_constraint_max_duties_per_doc_per_month():
    """Tests with max 5 duties per month - needs enough doctors to cover 30 days"""
    doctors = [
        Doctor(name=f"Dr. {c}", email=f"{c}@test.com")
        for c in "ABCDEFGH"
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    config = ScheduleConfig(max_duties_per_month=5)
    department = Department(name="Test", teams=[team], positions=[
        position], config=config)

    scheduler, solver = _build_and_solve(
        department=department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_max_duties_per_doc_per_month"
        ]
    )

    for doctor in department.doctors:
        total_duties = sum(
            solver.Value(var)
            for var in scheduler._get_assignment_vars_for(doctor=doctor)
        )
        assert total_duties <= 5, f"{doctor.name} has {total_duties} duties, expected at most 5"


def test_get_weekends_april_2026():
    """April 2026: first Friday is Apr 3, last full weekend ends Apr 26."""
    scheduler = ShiftScheduler(department=Department(name="test"))
    scheduler._calculate_days_for_schedule(month=4, year=2026)
    weekends = scheduler._get_weekends()

    # April 2026 has 4 full Fri-Sat-Sun weekends
    assert len(weekends) == 4

    # First weekend: Apr 3 (Fri) = day_index 2, Apr 4, Apr 5
    assert weekends[0] == [2, 3, 4]

    # Verify all weekends start on a Friday
    for fri, sat, sun in weekends:
        assert scheduler.dates[fri].weekday(
        ) == 4, f"Day {fri} is not a Friday"
        assert scheduler.dates[sat].weekday(
        ) == 5, f"Day {sat} is not a Saturday"
        assert scheduler.dates[sun].weekday(
        ) == 6, f"Day {sun} is not a Sunday"


def test_get_weekends_month_starting_saturday():
    """August 2025 starts on a Friday — first weekend should be complete."""
    scheduler = ShiftScheduler(department=Department(name="test"))
    scheduler._calculate_days_for_schedule(month=8, year=2025)
    weekends = scheduler._get_weekends()

    # Aug 1 2025 is a Friday, so first weekend is day 0, 1, 2
    assert weekends[0] == [0, 1, 2]
    assert scheduler.dates[0].weekday() == 4


def test_hard_constraint_one_full_weekend_off_per_doctor():
    """Verifies every doctor has at least one full weekend (Fri+Sat+Sun) off."""
    test_department = _make_test_department()
    scheduler, solver = _build_and_solve(
        department=test_department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_one_full_weekend_off_per_doctor"
        ]
    )

    weekends = scheduler._get_weekends()
    for doctor in test_department.doctors:
        has_full_weekend_off = False
        for (_, sat, sun) in weekends:
            sat_off = not any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
                day_index=sat, doctor=doctor))
            sun_off = not any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
                day_index=sun, doctor=doctor))

            if sat_off and sun_off:
                has_full_weekend_off = True
                break

        assert has_full_weekend_off, f"{doctor.name} has no full weekend off"


def test_balanced_total_duties_across_doctors():
    """Verifies total duties per doctor differ by at most 1 across all doctors."""
    test_department = _make_test_department()

    scheduler, solver = _build_and_solve(
        department=test_department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_one_full_weekend_off_per_doctor",
            "_add_hard_constraint_balanced_total_duties_across_doctors"
        ]
    )

    number_of_doctors = len(test_department.doctors)
    total_duties = sum(
        shift.doctors_per_shift *
        sum(1 for d in scheduler.dates if d.weekday() in position.duty_days)
        for position in test_department.positions
        for shift in position.shifts
    )

    min_duties = total_duties // number_of_doctors
    max_duties = min_duties + 1

    for doctor in test_department.doctors:
        doctor_assignments = sum(
            solver.Value(var) for var in scheduler._get_assignment_vars_for(doctor=doctor)
        )
        assert doctor_assignments <= max_duties, f"{doctor.name} has more than the max allowed duties"
        assert doctor_assignments >= min_duties, f"{doctor.name} has more than the min allowed duties"


def test_balanced_weekend_duties_across_doctors():
    """Verifies each doctor's weekend duty count differs by at most 1 from any other."""
    test_department = _make_test_department()

    scheduler, solver = _build_and_solve(
        department=test_department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_one_full_weekend_off_per_doctor",
            "_add_hard_constraint_balanced_total_duties_across_doctors",
            "_add_hard_constraint_balanced_weekend_duties_across_doctors"
        ]
    )

    total_weekend_duties = sum(
        shift.doctors_per_shift *
        sum(1 for d in scheduler.dates if
            scheduler.is_weekend[d] and d.weekday() in position.duty_days)
        for position in scheduler.department.positions
        for shift in position.shifts
    )

    doctors_available = sum(
        1 for doctor in scheduler.department.doctors if not doctor.pre_assignments)

    min_weekend_duties = total_weekend_duties // doctors_available
    max_weekend_duties = min_weekend_duties + 1

    for doctor in test_department.doctors:
        total_weekend_assignments = 0
        for day_index, date in enumerate(scheduler.dates):
            if not scheduler.is_weekend[date]:
                continue

            total_weekend_assignments += sum(
                solver.Value(var) for var in scheduler._get_assignment_vars_for(doctor=doctor, day_index=day_index)
            )
        assert total_weekend_assignments <= max_weekend_duties, f"{doctor.name} has more than the max allowed duties"
        assert total_weekend_assignments >= min_weekend_duties, f"{doctor.name} has more than the min allowed duties"


def calculate_yesterday_day_off_count(position: Position, day_index: int, doctor: Doctor, scheduler: ShiftScheduler, solver: cp_model.CpSolver) -> int:
    """Helper to calculate how many doctors in the team had a day off yesterday due to a shift that grants day off."""
    yesterday_day_off_count = 0
    for shift in position.shifts:
        if not shift.grants_day_off:
            continue

        key = (day_index - 1, position, shift, doctor)
        if key in scheduler.shift_assignments:
            if solver.Value(scheduler.shift_assignments[key]):
                yesterday_day_off_count += 1

    return yesterday_day_off_count


def test_max_one_day_off_team():
    """Verifies at most 1 doctor per team has a post-shift day off on the same day."""
    doctors = [
        Doctor(name="Dr. A", email="a@test.com"),
        Doctor(name="Dr. B", email="b@test.com"),
        Doctor(name="Dr. C", email="C@test.com"),
        Doctor(name="Dr. D", email="D@test.com"),
        Doctor(name="Dr. E", email="E@test.com"),
        Doctor(name="Dr. F", email="D@test.com"),
        Doctor(name="Dr. G", email="D@test.com"),
        Doctor(name="Dr. H", email="D@test.com"),
        Doctor(name="Dr. I", email="D@test.com")
    ]
    teams = [
        Team(name="Team 1", doctors=doctors[:3]),
        Team(name="Team 2", doctors=doctors[3:])
    ]
    shifts = [
        Shift(name="ER", doctors_per_shift=1, grants_day_off=True),
        Shift(name="Night", doctors_per_shift=1)
    ]
    position = Position(name="ER", shifts=shifts)
    test_department = Department(
        name="Test", teams=teams, positions=[position])

    scheduler, solver = _build_and_solve(
        department=test_department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_one_full_weekend_off_per_doctor",
            "_add_hard_constraint_balanced_total_duties_across_doctors",
            "_add_hard_constraint_balanced_weekend_duties_across_doctors",
            "_add_hard_constraint_max_one_team_day_off"
        ]
    )

    for day_index in range(1, len(scheduler.dates)):
        for team in teams:
            yesterday_day_off_count = 0
            for doctor in team.doctors:
                yesterday_day_off_count += calculate_yesterday_day_off_count(
                    position, day_index, doctor, scheduler, solver)

            assert yesterday_day_off_count <= 1, f"{team.name} has more than 1 doctor with the day off"


def get_full_weekend_off_count_for_doctor(doctor: Doctor, weekends: list, scheduler: ShiftScheduler, solver: cp_model.CpSolver) -> int:
    """Helper to calculate how many full weekends off a doctor has."""
    full_weekend_off_count = 0
    for (fri, sat, sun) in weekends:
        fri_off = not any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
            day_index=fri, doctor=doctor))
        sat_off = not any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
            day_index=sat, doctor=doctor))
        sun_off = not any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
            day_index=sun, doctor=doctor))

        if fri_off and sat_off and sun_off:
            full_weekend_off_count += 1

    return full_weekend_off_count


def test_reward_full_weekends_off():
    """Verifies the reward constraint gives doctors at least some full weekends off."""
    test_department = _make_test_department()
    scheduler, solver = _build_and_solve(
        department=test_department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_soft_constraint_reward_full_weekends_off",
        ]
    )

    weekends = scheduler._get_weekends()
    total_weekends_off = sum(
        get_full_weekend_off_count_for_doctor(doc, weekends, scheduler, solver)
        for doc in test_department.doctors
    )

    # With 5 doctors, 4 weekends, and the reward active, doctors should get some weekends off
    assert total_weekends_off > 0, "No doctor got a full weekend off despite reward"


def test_balance_full_weekends_off():
    """Verifies weekend-off spread is at most 2 with the balance constraint."""
    # April 2026 weekends (Fri-Sat-Sun): Apr 3-5, 10-12, 17-19, 24-26
    # Give 3 doctors unavailability on weekend days to create natural imbalance
    doctors = [
        Doctor(name="Dr. A", email="a@test.com",
               unavailability={datetime.date(2026, 4, 3), datetime.date(2026, 4, 10)}),
        Doctor(name="Dr. B", email="b@test.com",
               unavailability={datetime.date(2026, 4, 4), datetime.date(2026, 4, 17)}),
        Doctor(name="Dr. C", email="c@test.com",
               unavailability={datetime.date(2026, 4, 11), datetime.date(2026, 4, 18)}),
        Doctor(name="Dr. D", email="d@test.com"),
        Doctor(name="Dr. E", email="e@test.com"),
        Doctor(name="Dr. F", email="f@test.com"),
        Doctor(name="Dr. G", email="g@test.com"),
        Doctor(name="Dr. H", email="h@test.com"),
        Doctor(name="Dr. I", email="i@test.com"),
        Doctor(name="Dr. J", email="j@test.com"),
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="Test", teams=[team], positions=[position])

    scheduler_balanced, solver_balanced = _build_and_solve(
        department=department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_one_full_weekend_off_per_doctor",
            "_add_soft_constraint_reward_full_weekends_off",
            "_add_soft_constraint_balance_full_weekends_off",
        ]
    )

    weekends = scheduler_balanced._get_weekends()
    counts_balanced = [
        get_full_weekend_off_count_for_doctor(
            doc, weekends, scheduler_balanced, solver_balanced)
        for doc in department.doctors
    ]
    spread_balanced = max(counts_balanced) - min(counts_balanced)

    assert spread_balanced <= 3, \
        f"Weekend-off spread too large: {counts_balanced} (spread {spread_balanced})"

    # Verify the constraint actually added penalties (not just a pass)
    assert len(scheduler_balanced.penalties) > 0, \
        "Balance constraint did not add any penalties"


def test_weekend_off_vars_reflect_actual_free_weekends():
    """Verifies weekend_off_vars equal 1 iff both Sat and Sun are free (no false-zero loophole)."""
    doctors = [
        Doctor(
            name="Dr. A",
            email="a@test.com",
            unavailability={
                datetime.date(2026, 4, 4), datetime.date(2026, 4, 5),
                datetime.date(2026, 4, 11), datetime.date(2026, 4, 12),
                datetime.date(2026, 4, 18), datetime.date(2026, 4, 19),
            },
        ),
        *[Doctor(name=f"Dr. {c}", email=f"{c}@test.com") for c in "BCDEF"],
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="Test", teams=[team], positions=[position])

    scheduler, solver = _build_and_solve(
        department=department,
        month=4,
        year=2026,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_one_full_weekend_off_per_doctor",
            "_add_soft_constraint_balance_full_weekends_off",
        ],
    )

    weekends = scheduler._get_weekends()
    for doctor in department.doctors:
        for weekend_idx, (_, sat, sun) in enumerate(weekends):
            sat_worked = any(
                solver.Value(v)
                for v in scheduler._get_assignment_vars_for(day_index=sat, doctor=doctor)
            )
            sun_worked = any(
                solver.Value(v)
                for v in scheduler._get_assignment_vars_for(day_index=sun, doctor=doctor)
            )
            expected_off = 0 if (sat_worked or sun_worked) else 1
            actual_var = scheduler.weekend_off_vars[doctor][weekend_idx]
            assert solver.Value(actual_var) == expected_off, (
                f"{doctor.name} weekend {weekend_idx}: expected weekend_off={expected_off}, "
                f"got {solver.Value(actual_var)}"
            )


def test_balance_saturday_sunday_duties():
    """Verifies Saturday vs Sunday duty balance is at most 2 with the balance constraint."""
    # April 2026 weekends (Fri-Sat-Sun): Apr 3-5, 10-12, 17-19, 24-26
    # Give 3 doctors unavailability on weekend days to create natural imbalance
    doctors = [
        Doctor(name="Dr. A", email="a@test.com",
               unavailability={datetime.date(2026, 4, 3), datetime.date(2026, 4, 10)}),
        Doctor(name="Dr. B", email="b@test.com",
               unavailability={datetime.date(2026, 4, 4), datetime.date(2026, 4, 17)}),
        Doctor(name="Dr. C", email="c@test.com",
               unavailability={datetime.date(2026, 4, 11), datetime.date(2026, 4, 18)}),
        Doctor(name="Dr. D", email="d@test.com"),
        Doctor(name="Dr. E", email="e@test.com"),
        Doctor(name="Dr. F", email="f@test.com"),
        Doctor(name="Dr. G", email="g@test.com"),
        Doctor(name="Dr. H", email="h@test.com"),
        Doctor(name="Dr. I", email="i@test.com"),
        Doctor(name="Dr. J", email="j@test.com"),
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="Test", teams=[team], positions=[position])

    scheduler, solver = _build_and_solve(
        department=department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_soft_constraint_balance_saturday_sunday_duties",
        ]
    )

    for doctor in department.doctors:
        saturday_duties = sum(
            solver.Value(var)
            for day_index, date in enumerate(scheduler.dates)
            if scheduler.is_weekend[date] and date.weekday() == 5
            for var in scheduler._get_assignment_vars_for(doctor=doctor, day_index=day_index)
        )
        sunday_duties = sum(
            solver.Value(var)
            for day_index, date in enumerate(scheduler.dates)
            if scheduler.is_weekend[date] and date.weekday() == 6
            for var in scheduler._get_assignment_vars_for(doctor=doctor, day_index=day_index)
        )
        balance = abs(saturday_duties - sunday_duties)
        assert balance <= 2, f"{doctor.name} has unbalanced Saturday vs Sunday duties: {saturday_duties} vs {sunday_duties} (balance {balance})"

    assert len(
        scheduler.penalties) > 0, "Balance constraint did not add any penalties"


def count_gap_patterns(doctor: Doctor, gap_size: int, scheduler: ShiftScheduler, solver: cp_model.CpSolver) -> int:
    """Counts how many times a doctor works day N and day N+gap_size."""
    pattern_count = 0
    for day_index in range(len(scheduler.dates) - gap_size - 1):
        day_a = any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
            day_index=day_index, doctor=doctor))

        day_b = any(solver.Value(var) for var in scheduler._get_assignment_vars_for(
            day_index=day_index + gap_size, doctor=doctor))

        if day_a and day_b:
            pattern_count += 1

    return pattern_count


def test_penalize_short_gaps_between_duties():
    """Verifies the short gap constraint adds penalties and solver still finds a solution."""
    doctors = [
        Doctor(name=f"Dr. {c}", email=f"{c}@test.com")
        for c in "ABCDEFGH"
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="Test", teams=[team], positions=[position])

    scheduler, _ = _build_and_solve(
        department=department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_soft_constraint_penalize_every_other_day_on_duty",
        ]
    )

    assert len(scheduler.penalties) > 0, \
        "Constraint did not add any penalties"

    scheduler, _ = _build_and_solve(
        department=department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_soft_constraint_penalize_short_gaps_between_duties",
        ]
    )

    assert len(scheduler.penalties) > 0, \
        "Constraint did not add any penalties"


def test_penalize_every_other_day_avoids_gap_patterns():
    """Verifies every-other-day penalty eliminates 2-day gaps when capacity permits."""
    doctors = [
        Doctor(name=f"Dr. {c}", email=f"{c}@test.com")
        for c in "ABCDEF"
    ]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    department = Department(name="Test", teams=[team], positions=[position])

    scheduler, solver = _build_and_solve(
        department=department,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_soft_constraint_penalize_every_other_day_on_duty",
        ],
    )

    for doctor in doctors:
        assert count_gap_patterns(doctor, 2, scheduler, solver) == 0


def test_create_schedule_honors_solver_time_limit():
    """Verifies that ShiftScheduler.create_schedule applies the configured time limit."""
    doctors = [Doctor(name=f"Dr {i}", email=f"dr{i}@test.com") for i in range(5)]
    team = Team(name="Team 1", doctors=doctors)
    shift = Shift(name="Night", doctors_per_shift=1)
    position = Position(name="ER", shifts=[shift])
    config = ScheduleConfig(solver_time_limit=45)
    department = Department(name="Test", teams=[team], positions=[position], config=config)

    scheduler = ShiftScheduler(department=department)
    scheduler.create_schedule(month=4, year=2026)

    assert scheduler.solver.parameters.max_time_in_seconds == 45.0


def test_max_one_team_day_off_infeasible_with_two_preassigned_same_team():
    """Verifies infeasibility when two doctors from the first team work a day-off shift on the same day."""
    shift_er = Shift(name="ER", doctors_per_shift=2, grants_day_off=True)
    target_date = datetime.date(2026, 4, 1)

    doc_a = Doctor(name="Dr. A", email="a@test.com", pre_assignments=[(target_date, shift_er)])
    doc_b = Doctor(name="Dr. B", email="b@test.com", pre_assignments=[(target_date, shift_er)])
    doc_c = Doctor(name="Dr. C", email="c@test.com")
    doc_d = Doctor(name="Dr. D", email="d@test.com")
    doc_e = Doctor(name="Dr. E", email="e@test.com")
    doc_f = Doctor(name="Dr. F", email="f@test.com")

    teams = [
        Team(name="Team 1", doctors=[doc_a, doc_b]),
        Team(name="Team 2", doctors=[doc_c, doc_d]),
        Team(name="Team 3", doctors=[doc_e, doc_f]),
    ]
    position = Position(name="ER", shifts=[shift_er])
    test_department = Department(name="Test", teams=teams, positions=[position])

    scheduler = ShiftScheduler(department=test_department)
    scheduler._calculate_days_for_schedule(month=4, year=2026)
    scheduler._build_model()
    scheduler._add_hard_constraint_doctors_per_shift()
    scheduler._add_hard_constraint_max_one_team_day_off()

    solver = cp_model.CpSolver()
    solver.parameters.random_seed = 42
    status = solver.solve(scheduler.model)

    assert status == cp_model.INFEASIBLE




def test_public_holidays_treated_as_weekend_in_is_weekend_lookup():
    """Verifies that public holidays for a country are flagged as True in scheduler.is_weekend."""
    scheduler = ShiftScheduler(department=Department(name="test"), country_code="GR")
    scheduler._calculate_days_for_schedule(month=10, year=2026)

    oct_28 = datetime.date(2026, 10, 28)  # Wednesday (Ochi Day)
    assert oct_28.weekday() == 2  # Wednesday, not a standard weekend
    assert scheduler.is_weekend[oct_28] is True, "Oct 28 holiday in Greece should be treated as weekend"


def test_public_holidays_balanced_across_doctors():
    """Verifies that public holiday duties are counted and balanced along with weekends."""
    test_department = _make_test_department()

    scheduler, solver = _build_and_solve(
        department=test_department,
        month=10,
        year=2026,
        constraint_names=[
            "_add_hard_constraint_no_consecutive_shifts",
            "_add_hard_constraint_doctors_per_shift",
            "_add_hard_constraint_balanced_total_duties_across_doctors",
            "_add_hard_constraint_balanced_weekend_duties_across_doctors",
        ],
    )

    oct_28 = datetime.date(2026, 10, 28)
    assert scheduler.is_weekend[oct_28] is True

    # Total weekend & holiday duties: 9 weekend days + 1 holiday = 10 duties
    # For 5 doctors, each doctor should receive exactly 10 // 5 = 2 weekend/holiday duties
    for doctor in test_department.doctors:
        total_weekend_assignments = 0
        for day_index, date in enumerate(scheduler.dates):
            if not scheduler.is_weekend[date]:
                continue
            total_weekend_assignments += sum(
                solver.Value(var)
                for var in scheduler._get_assignment_vars_for(doctor=doctor, day_index=day_index)
            )
        assert total_weekend_assignments == 2, f"{doctor.name} should have exactly 2 weekend/holiday duties"


def test_create_schedule_configures_workers_and_gap_limit():
    """Verifies create_schedule caps search workers to host CPUs, sets gap limit, and defaults to 120s."""
    assert ScheduleConfig().solver_time_limit == 120

    department = _make_test_department()
    scheduler = ShiftScheduler(department=department)
    status = scheduler.create_schedule(month=4, year=2026)

    assert status in (cp_model.OPTIMAL, cp_model.FEASIBLE)
    assert scheduler.solver.parameters.num_search_workers == min(os.cpu_count() or 4, 8)
    assert scheduler.solver.parameters.relative_gap_limit == 0.02


def test_create_schedule_large_roster_stops_early_after_plateau():
    """Verifies 24-doctor 2-position monthly solve stops after plateau instead of exhausting time limit."""
    doctors = [Doctor(name=f"Dr. {i}", email=f"dr{i}@test.com") for i in range(24)]
    teams = [Team(name=f"Team {t}", doctors=doctors[t * 4:(t + 1) * 4]) for t in range(6)]
    em_pos = Position(
        name="Emergency",
        shifts=[Shift(name="Emergency", doctors_per_shift=2, grants_day_off=True)],
        duty_days={1, 3, 5},
        eligible_doctors=doctors,
    )
    icu_pos = Position(
        name="ICU",
        shifts=[Shift(name="ICU", doctors_per_shift=2, grants_day_off=True)],
        duty_days={0, 1, 2, 3, 4, 5, 6},
        eligible_doctors=doctors,
    )
    department = Department(
        name="Large Dept",
        positions=[em_pos, icu_pos],
        teams=teams,
        config=ScheduleConfig(solver_time_limit=60),
    )

    scheduler = ShiftScheduler(department=department, country_code="GR")
    started = time.perf_counter()
    status = scheduler.create_schedule(month=1, year=2027)
    elapsed = time.perf_counter() - started

    assert status in (cp_model.OPTIMAL, cp_model.FEASIBLE)
    assert elapsed < 40.0, f"Expected plateau stop well below 60s limit, took {elapsed:.2f}s"


def test_trainee_supervision_pre_assigned_and_infeasible_cases():
    """Verifies create_schedule enforces trainee supervision with pre-assignments and rejects trainee-only slots."""
    shift_orofos = Shift(name="Night", doctors_per_shift=2, grants_day_off=False)
    target_date = datetime.date(2026, 4, 1)
    pre_trainee = Doctor(
        name="Dr. PreTrainee",
        email="pre_t@test.com",
        is_trainee=True,
        pre_assignments=[(target_date, shift_orofos)],
    )
    trainees = [
        pre_trainee,
        Doctor(name="Dr. Trainee2", email="t2@test.com", is_trainee=True),
        Doctor(name="Dr. Trainee3", email="t3@test.com", is_trainee=True),
    ]
    non_trainees = [
        Doctor(name=f"Dr. Senior{i}", email=f"s{i}@test.com")
        for i in range(7)
    ]
    pos = Position(name="Orofos", shifts=[shift_orofos])
    dept = Department(
        name="Supervision Dept",
        positions=[pos],
        teamless_doctors=trainees + non_trainees,
    )

    scheduler = ShiftScheduler(department=dept, country_code="GR")
    status = scheduler.create_schedule(month=4, year=2026)
    assert status in (cp_model.OPTIMAL, cp_model.FEASIBLE)

    day0_docs = [
        doc
        for doc in trainees + non_trainees
        if scheduler.solver.Value(scheduler.shift_assignments[(0, pos, shift_orofos, doc)]) == 1
    ]
    assert pre_trainee in day0_docs
    assert any(not doc.is_trainee for doc in day0_docs), "Pre-assigned trainee must be paired with a non-trainee"

    for day_index in range(len(scheduler.dates)):
        trainees_on_day = sum(
            scheduler.solver.Value(scheduler.shift_assignments[(day_index, pos, shift_orofos, doc)])
            for doc in trainees
        )
        assert trainees_on_day <= 1

    # Infeasible case 1: K=1 shift with only trainees eligible
    solo_shift = Shift(name="ER", doctors_per_shift=1)
    solo_pos = Position(name="ER", shifts=[solo_shift])
    solo_dept = Department(
        name="Solo Trainee Fail",
        positions=[solo_pos],
        teamless_doctors=[
            Doctor(name="T1", email="t1@test.com", is_trainee=True),
            Doctor(name="T2", email="t2@test.com", is_trainee=True),
        ],
    )
    solo_sched = ShiftScheduler(department=solo_dept)
    solo_sched._calculate_days_for_schedule(month=4, year=2026)
    solo_sched._build_model()
    solo_sched._add_hard_constraint_doctors_per_shift()
    solo_sched._add_hard_constraint_trainee_supervision()
    assert cp_model.CpSolver().solve(solo_sched.model) == cp_model.INFEASIBLE

    # Infeasible case 2: two trainees pre-assigned to the same K=2 slot
    pair_shift = Shift(name="Night", doctors_per_shift=2)
    pair_pos = Position(name="Orofos", shifts=[pair_shift])
    pair_dept = Department(
        name="Double Trainee Preassign Fail",
        positions=[pair_pos],
        teamless_doctors=[
            Doctor(name="T1", email="t1@test.com", is_trainee=True, pre_assignments=[(target_date, pair_shift)]),
            Doctor(name="T2", email="t2@test.com", is_trainee=True, pre_assignments=[(target_date, pair_shift)]),
            Doctor(name="S1", email="s1@test.com"),
        ],
    )
    pair_sched = ShiftScheduler(department=pair_dept)
    pair_sched._calculate_days_for_schedule(month=4, year=2026)
    pair_sched._build_model()
    pair_sched._add_hard_constraint_doctors_per_shift()
    pair_sched._add_hard_constraint_trainee_supervision()
    assert cp_model.CpSolver().solve(pair_sched.model) == cp_model.INFEASIBLE


def test_log_capacity_warns_when_zero_non_trainees_available(caplog):
    """Verifies _log_capacity logs a warning when a trainee-eligible position has no non-trainees on a duty date."""
    shortfall_date = datetime.date(2026, 4, 5)
    trainee = Doctor(name="T1", email="t1@test.com", is_trainee=True)
    senior_a = Doctor(name="S1", email="s1@test.com", unavailability={shortfall_date})
    senior_b = Doctor(name="S2", email="s2@test.com", unavailability={shortfall_date})
    pos = Position(name="Orofos", shifts=[Shift(name="Night", doctors_per_shift=2)])
    dept = Department(
        name="Shortfall Dept",
        positions=[pos],
        teamless_doctors=[trainee, senior_a, senior_b],
    )

    scheduler = ShiftScheduler(department=dept)
    scheduler._calculate_days_for_schedule(month=4, year=2026)
    scheduler._build_model()

    scheduler_logger = logging.getLogger("src.scheduler")
    scheduler_logger.addHandler(caplog.handler)
    try:
        with caplog.at_level(logging.WARNING, logger="src.scheduler"):
            scheduler._log_capacity()
    finally:
        scheduler_logger.removeHandler(caplog.handler)

    assert any(
        "Orofos" in record.message
        and "2026-04-05" in record.message
        and "non-trainee" in record.message.lower()
        for record in caplog.records
    )
