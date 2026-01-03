#!/usr/bin/env python3
"""
Convert S32Z2_IOMUX.xlsx to KiPart-compatible CSV files.

Generates two CSV files:
- S32Z2_BGA594.csv
- S32Z2_BGA400.csv

Each file contains pin definitions grouped into units by power domain
and special function categories (JTAG, CLK, BOOT, etc.).
"""

import re
import openpyxl
from collections import defaultdict
from pathlib import Path


# Special function pins that override power domain grouping
# SYSTEM unit: JTAG, test, reset and other system pins
SYSTEM_PINS = {
    'TDI', 'TDO', 'TMS', 'TCK', 'JCOMP', 'TEST',
    'TEST_TD_CT', 'TEST_TD_AN', 'POST_AN',
    'POR_B', 'RESET_B', 'F_RES_B', 'FTEST'
}

# Clock pins go to SYSTEM (too few for separate unit)
CLK_PINS = {
    'EXTAL', 'XTAL', 'CLKOUT_1', 'CLKOUT_4',
    'LVDS_TEST_CLK_P', 'LVDS_TEST_CLK_N'
}

# SYSTEM unit also includes boot mode pins (too few for separate unit)
BOOT_PINS = {
    'BOOTMOD_0', 'BOOTMOD_1'
}

# These go to SYSTEM as well
SYSTEM_PINS_EXTRA = {
    'PMIC_SENSE', 'ERR_0'
}

# Prefixes for RCON pins (to match RCON_xxx patterns)
RCON_PREFIX = 'RCON'

# Pin name format configuration
# 'prefix' -> PAD_000:GPIO[0]/PAD_000:LIN_0_TX/... (PAD context on each alternate)
# 'first'  -> PAD_000/GPIO[0]/LIN_0_TX/... (PAD only as first element)
PIN_NAME_FORMAT = 'prefix'

# Power domain to unit name mapping
DOMAIN_TO_UNIT = {
    'VDD_IO_ETH_0': 'ETH_0',
    'VDD_IO_ETH_1': 'ETH_1',
    'VDD_IO_QSPI_0': 'QSPI_0',
    'VDD_IO_QSPI_1': 'QSPI_1',
    'VDD_HV_IO_LFAST': 'LFAST',
    'VDD_IO_A_J_POR': 'IO_A',
    'VDD_IO_B*': 'IO_B',
    'VDD_IO_C': 'IO_C',
    'VDD_IO_D': 'IO_D',
    'VDD_IO_E*': 'IO_E',
    'VDD_IO_F*': 'IO_F',
    'VDD_IO_G*': 'IO_G',
    'VDD_IO_H': 'IO_H',
    'VDD_IO_I': 'IO_I',
}


def domain_to_unit(domain: str) -> str:
    """Map power domain to unit name."""
    if not domain:
        return 'MISC'
    domain = domain.strip()
    if domain in DOMAIN_TO_UNIT:
        return DOMAIN_TO_UNIT[domain]
    # Try partial match
    for key, unit in DOMAIN_TO_UNIT.items():
        if key.rstrip('*') in domain or domain in key:
            return unit
    return 'MISC'


def direction_to_type(direction: str) -> str:
    """Map pin direction to KiPart type."""
    if not direction:
        return 'bidirectional'
    direction = direction.strip().upper()
    if direction == 'I/O':
        return 'bidirectional'
    elif direction == 'I':
        return 'input'
    elif direction == 'O':
        return 'output'
    return 'bidirectional'


def get_special_unit(signal_name: str) -> str | None:
    """Check if signal belongs to a special unit (SYSTEM)."""
    # Check exact matches first
    if signal_name in SYSTEM_PINS:
        return 'SYSTEM'
    # Clock pins go to SYSTEM (too few for separate unit)
    if signal_name in CLK_PINS:
        return 'SYSTEM'
    # BOOTMOD and related pins go to SYSTEM (too few for separate unit)
    if signal_name in BOOT_PINS or signal_name in SYSTEM_PINS_EXTRA:
        return 'SYSTEM'

    # Check for prefix matches (e.g., TMS_O matches TMS)
    for sys_pin in SYSTEM_PINS:
        if signal_name.startswith(sys_pin + '_') or signal_name.startswith(sys_pin + '['):
            return 'SYSTEM'

    # RCON is embedded in pin name, not used for unit assignment
    # (handled separately in generate_csv)

    return None


def is_valid_pin(pin: str) -> bool:
    """Check if a pin designation is valid (e.g., 'AD15', not 'N/A' or '-')."""
    if not pin:
        return False
    pin = pin.strip()
    if pin in ('-', 'N/A', 'None', ''):
        return False
    # Valid BGA pins are like A1, AB12, etc. - start with letter(s) and end with number(s)
    # Also reject pins with '/' which are merged references
    if '/' in pin:
        return False
    # Check format: one or two letters followed by one or two digits
    return bool(re.match(r'^[A-Z]{1,2}\d{1,2}$', pin))


def parse_io_signal_table(ws) -> dict:
    """
    Parse IO Signal Table sheet.

    Returns dict keyed by PAD name with structure:
    {
        'PAD_000': {
            'functions': ['GPIO[0]', 'LIN_0_TX', ...],
            'bga594': 'AD15',
            'bga400': 'W13',
            'domain': 'VDD_IO_G*',
            'direction': 'I/O'
        }
    }
    """
    pads = defaultdict(lambda: {
        'functions': [],
        'bga594': None,
        'bga400': None,
        'domain': None,
        'direction': None
    })

    for row in ws.iter_rows(min_row=3, values_only=True):
        port = row[0]  # Port (PAD_xxx)
        function = row[4]  # Function
        direction = row[7]  # Direction
        bga594 = row[9]  # BGA594 pin
        bga400 = row[10]  # BGA400 pin
        domain = row[11]  # I/O Power Domain

        if not port or not function:
            continue

        pad = pads[port]

        # Add function to list
        if function not in pad['functions']:
            pad['functions'].append(function)

        # Set physical pin locations (only from first row with GPIO function)
        # Validate pin format before accepting
        if bga594 and not pad['bga594']:
            bga594_str = str(bga594).strip()
            if is_valid_pin(bga594_str):
                pad['bga594'] = bga594_str
        if bga400 and not pad['bga400']:
            bga400_str = str(bga400).strip()
            if is_valid_pin(bga400_str):
                pad['bga400'] = bga400_str
        if domain and not pad['domain']:
            pad['domain'] = domain.strip()
        if direction and not pad['direction']:
            pad['direction'] = direction

    return dict(pads)


def parse_supply_pins(ws) -> list:
    """
    Parse Supply Pins sheet.

    Returns list of dicts:
    [
        {'function': 'VSS', 'bga594': ['A2', 'A24', ...], 'bga400': ['A1', ...], 'type': 'power_in'},
        ...
    ]
    """
    pins = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        function = row[0]
        description = row[1]
        voltage = row[2]
        bga594_raw = row[4]
        bga400_raw = row[5]

        if not function or function == '-':
            continue

        # Parse comma-separated pin lists, filtering invalid entries
        bga594_pins = []
        bga400_pins = []

        if bga594_raw:
            for p in str(bga594_raw).replace(' ', '').split(','):
                p = p.strip()
                if is_valid_pin(p):
                    bga594_pins.append(p)
        if bga400_raw:
            for p in str(bga400_raw).replace(' ', '').split(','):
                p = p.strip()
                if is_valid_pin(p):
                    bga400_pins.append(p)

        if bga594_pins or bga400_pins:
            pins.append({
                'function': function,
                'description': description or '',
                'bga594': bga594_pins,
                'bga400': bga400_pins,
                'type': 'power_in'
            })

    return pins


def parse_misc_pins(ws) -> list:
    """
    Parse Misc With Pin Controls sheet (ADC, analog pins).

    Returns list of dicts with pin info.
    """
    pins = []

    for row in ws.iter_rows(min_row=3, values_only=True):
        port = row[0]  # Port name
        function = row[3]  # Function
        direction = row[6]  # Direction
        bga594 = str(row[8]) if row[8] else None  # BGA594
        bga400 = str(row[9]) if row[9] else None  # BGA400

        if not function or port == '-':
            continue

        # Validate pins
        bga594 = bga594 if is_valid_pin(bga594) else None
        bga400 = bga400 if is_valid_pin(bga400) else None

        if bga594 or bga400:
            pins.append({
                'port': port or function,
                'function': function,
                'bga594': bga594,
                'bga400': bga400,
                'direction': direction or 'I/O',
                'type': 'passive'  # Analog pins
            })

    return pins


def format_pin_name(pad_name: str, functions: list) -> str:
    """Format pin name based on PIN_NAME_FORMAT setting.

    'prefix' -> PAD_000:GPIO[0]/PAD_000:LIN_0_TX/... (PAD context on each alternate)
    'first'  -> PAD_000/GPIO[0]/LIN_0_TX/... (PAD only as first element)

    If an RCON function exists, it's embedded in the pad name: PAD_000[RCON18]:...
    """
    # Extract RCON function if present (it's a boot-sample property, not an alternate)
    rcon_func = None
    other_functions = []
    for f in functions:
        if f.startswith(RCON_PREFIX):
            rcon_func = f
        else:
            other_functions.append(f)

    # Build pad name with RCON suffix if present
    if rcon_func:
        pad_with_rcon = f"{pad_name}[{rcon_func}]"
    else:
        pad_with_rcon = pad_name

    # Add functions (GPIO first if present)
    gpio_funcs = [f for f in other_functions if f.startswith('GPIO')]
    other_funcs = [f for f in other_functions if not f.startswith('GPIO')]
    all_funcs = gpio_funcs + other_funcs

    if PIN_NAME_FORMAT == 'prefix':
        # Prefix each function with PAD_xxx[RCONyy]:
        parts = [f"{pad_with_rcon}:{func}" for func in all_funcs]
    else:
        # PAD as first element, then functions
        parts = [pad_with_rcon] + all_funcs

    return '/'.join(parts)


IO_UNIT_SIZE = 32  # Target size for merged IO units


def generate_csv(package: str, io_data: dict, supply_pins: list, misc_pins: list) -> str:
    """Generate KiPart CSV content for a package."""

    bga_key = 'bga594' if package == 'BGA594' else 'bga400'

    lines = []
    lines.append(f'S32Z2_{package}')
    lines.append('Pin, Name, Unit, Type')

    # Track used pins to avoid duplicates
    used_pins = set()

    # 1. Add Power pins (PWR unit)
    for supply in supply_pins:
        pins = supply[bga_key]
        func = supply['function']
        pin_type = supply['type']

        for pin in pins:
            if pin and pin not in used_pins:
                used_pins.add(pin)
                lines.append(f'{pin},{func},PWR,{pin_type}')

    # 2. Add Analog/Misc pins (ANA for ADC/DSPI, SYSTEM for others)
    seen_misc_pins = set()
    for misc in misc_pins:
        pin = misc[bga_key]
        if pin and pin not in used_pins and pin not in seen_misc_pins:
            seen_misc_pins.add(pin)
            used_pins.add(pin)
            # Build name, avoiding case-insensitive duplicates (e.g., POR_B/POR_b)
            port = misc['port'] or ''
            func = misc['function'] or ''
            if port.lower() == func.lower():
                name = port or func
            elif port and func and port != func:
                name = f"{port}/{func}"
            else:
                name = port or func

            # Determine unit based on pin name
            # Only ADC goes to ANA; DSPI_10 is part of LFAST interface
            if 'ADC' in port:
                unit = 'ANA'
            elif 'LFAST' in port or 'DSPI_10' in port:
                unit = 'LFAST'
            elif 'AUR' in port or 'AURORA' in port:
                unit = 'AURORA'
            elif 'DDR' in port:
                unit = 'DDR'
            else:
                # Clock pins (LVDS, EXTAL, XTAL), RCON, and others go to SYSTEM
                unit = 'SYSTEM'

            lines.append(f"{pin},{name},{unit},{misc['type']}")

    # 3. Add IO pins grouped by unit
    # Collect IO_x pins separately for merging
    io_pins = []  # List of (pin, name, pin_type) for generic IO pins

    for pad_name, pad_data in sorted(io_data.items()):
        pin = pad_data[bga_key]
        if not pin or pin in used_pins:
            continue

        used_pins.add(pin)

        # Format the name with all functions
        name = format_pin_name(pad_name, pad_data['functions'])

        # Determine unit - power domain takes priority for interface pins
        domain_unit = domain_to_unit(pad_data['domain'])

        # For interface pins (ETH, QSPI, LFAST), use power domain
        # RCON is now embedded in pin name, not used for unit assignment
        if domain_unit in ('ETH_0', 'ETH_1', 'QSPI_0', 'QSPI_1', 'LFAST'):
            unit = domain_unit
        else:
            # Check special functions for non-interface pins (excluding RCON)
            unit = None
            for func in pad_data['functions']:
                if func.startswith(RCON_PREFIX):
                    continue  # RCON is in pin name, not for unit assignment
                special = get_special_unit(func)
                if special:
                    unit = special
                    break
                # Check for LFAST function - move to LFAST unit
                if 'LFAST' in func:
                    unit = 'LFAST'
                    break

            if not unit:
                unit = domain_unit

        # Determine pin type
        pin_type = direction_to_type(pad_data['direction'])

        # Collect IO_x pins for merging, add others directly
        if unit.startswith('IO_'):
            io_pins.append((pin, name, pin_type))
        else:
            lines.append(f'{pin},{name},{unit},{pin_type}')

    # 4. Merge IO pins into IO_1, IO_2, etc. with IO_UNIT_SIZE pins each
    # Overflow goes to the last numbered unit (not a separate small unit)
    if io_pins:
        num_full_units = len(io_pins) // IO_UNIT_SIZE
        num_units = max(1, num_full_units)  # At least 1 unit
        last_unit_start = (num_units - 1) * IO_UNIT_SIZE

        for i, (pin, name, pin_type) in enumerate(io_pins):
            # First (num_units-1) units get IO_UNIT_SIZE pins, last unit gets the rest
            if i < last_unit_start:
                unit_index = i // IO_UNIT_SIZE
            else:
                unit_index = num_units - 1
            unit = f'IO_{unit_index + 1}'
            lines.append(f'{pin},{name},{unit},{pin_type}')

    # Add blank line to terminate part
    lines.append('')

    return '\n'.join(lines)


def main():
    script_dir = Path(__file__).parent
    project_dir = script_dir.parent
    excel_path = project_dir / 'S32Z2_IOMUX.xlsx'

    print(f"Loading {excel_path}...")
    wb = openpyxl.load_workbook(excel_path, read_only=True)

    print("Parsing IO Signal Table...")
    io_data = parse_io_signal_table(wb['IO Signal Table'])
    print(f"  Found {len(io_data)} PADs")

    print("Parsing Supply Pins...")
    supply_pins = parse_supply_pins(wb['Supply Pins'])
    print(f"  Found {len(supply_pins)} supply pin types")

    print("Parsing Misc Pins...")
    misc_pins = parse_misc_pins(wb['Misc With Pin Controls'])
    print(f"  Found {len(misc_pins)} misc/analog pins")

    for package in ['BGA594', 'BGA400']:
        print(f"\nGenerating {package} CSV...")
        csv_content = generate_csv(package, io_data, supply_pins, misc_pins)

        output_path = project_dir / f'S32Z2_{package}.csv'
        output_path.write_text(csv_content)
        print(f"  Written to {output_path}")

        # Count pins and units
        lines = csv_content.strip().split('\n')
        pin_lines = [l for l in lines if l and ',' in l and not l.startswith('Pin,')]
        units = set(l.split(',')[2] for l in pin_lines if len(l.split(',')) > 2)
        print(f"  Total pins: {len(pin_lines)}")
        print(f"  Units: {sorted(units)}")

    print("\nDone! Run kipart and post-process to generate KiCAD symbols:")
    print("  kipart -w -b -o S32Z2_BGA594.kicad_sym S32Z2_BGA594.csv")
    print("  kipart -w -b -o S32Z2_BGA400.kicad_sym S32Z2_BGA400.csv")
    print("  python scripts/postprocess_kipart.py S32Z2_BGA594.kicad_sym S32Z2_BGA400.kicad_sym")


if __name__ == '__main__':
    main()
