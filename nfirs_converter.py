#!/usr/bin/env python3
"""
NFIRS Data Converter
Converts NFIRS 5.0 pipe-delimited export files to Excel workbook.
"""

import os
import re
from datetime import datetime
from pathlib import Path
from dataclasses import dataclass, field
from typing import Optional, List, Dict
from collections import defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter


# =============================================================================
# NFIRS CODE LOOKUP TABLES
# =============================================================================

INCIDENT_TYPE_CODES = {
    # 100 Series - Fire
    "100": "Fire, other",
    "111": "Building fire",
    "112": "Fires in structure other than in a building",
    "113": "Cooking fire, confined to container",
    "114": "Chimney or flue fire, confined to chimney or flue",
    "115": "Incinerator overload or malfunction, fire confined",
    "116": "Fuel burner/boiler malfunction, fire confined",
    "117": "Commercial compactor fire, confined to rubbish",
    "118": "Trash or rubbish fire, contained",
    "120": "Fire in mobile property used as a fixed structure, other",
    "121": "Fire in mobile home used as fixed residence",
    "122": "Fire in motor home, camper, recreational vehicle",
    "123": "Fire in portable building, fixed location",
    "130": "Mobile property (vehicle) fire, other",
    "131": "Passenger vehicle fire",
    "132": "Road freight or transport vehicle fire",
    "133": "Rail vehicle fire",
    "134": "Water vehicle fire",
    "135": "Aircraft fire",
    "136": "Self-propelled motor home or recreational vehicle",
    "137": "Camper or recreational vehicle (RV) fire",
    "138": "Off-road vehicle or heavy equipment fire",
    "140": "Natural vegetation fire, other",
    "141": "Forest, woods or wildland fire",
    "142": "Brush or brush-and-grass mixture fire",
    "143": "Grass fire",
    "150": "Outside rubbish fire, other",
    "151": "Outside rubbish, trash or waste fire",
    "152": "Garbage dump or sanitary landfill fire",
    "153": "Construction or demolition landfill fire",
    "154": "Dumpster or other outside trash receptacle fire",
    "155": "Outside stationary compactor/compacted trash fire",
    "160": "Special outside fire, other",
    "161": "Outside storage fire",
    "162": "Outside equipment fire",
    "163": "Outside gas or vapor combustion explosion",
    "164": "Outside mailbox fire",
    "170": "Cultivated vegetation, crop fire, other",
    "171": "Cultivated grain or crop fire",
    "172": "Cultivated orchard or vineyard fire",
    "173": "Cultivated trees or nursery stock fire",

    # 200 Series - Overpressure Rupture, Explosion, Overheat
    "200": "Overpressure rupture, explosion, overheat, other",
    "210": "Overpressure rupture from steam, other",
    "211": "Overpressure rupture of steam pipe or pipeline",
    "212": "Overpressure rupture of steam boiler",
    "213": "Steam rupture of pressure or process vessel",
    "220": "Overpressure rupture from air or gas, other",
    "221": "Overpressure rupture of air or gas pipe/pipeline",
    "222": "Overpressure rupture of boiler from air or gas",
    "223": "Air or gas rupture of pressure or process vessel",
    "231": "Chemical reaction rupture of process vessel",
    "240": "Explosion (no fire), other",
    "241": "Munitions or bomb explosion (no fire)",
    "242": "Blasting agent explosion (no fire)",
    "243": "Fireworks explosion (no fire)",
    "244": "Dust explosion (no fire)",
    "251": "Excessive heat, scorch burns with no ignition",

    # 300 Series - Rescue & Emergency Medical Service
    "300": "Rescue, EMS incident, other",
    "311": "Medical assist, assist EMS crew",
    "320": "Emergency medical service, other",
    "321": "EMS call, excluding vehicle accident with injury",
    "322": "Motor vehicle accident with injuries",
    "323": "Motor vehicle/pedestrian accident (MV Ped)",
    "324": "Motor vehicle accident with no injuries",
    "331": "Lock-in (if lock out, use 511)",
    "340": "Search, other",
    "341": "Search for person on land",
    "342": "Search for person in water",
    "343": "Search for person underground",
    "350": "Extrication, rescue, other",
    "351": "Extrication of victim(s) from building/structure",
    "352": "Extrication of victim(s) from vehicle",
    "353": "Removal of victim(s) from stalled elevator",
    "354": "Trench/below-grade rescue",
    "355": "Confined space rescue",
    "356": "High-angle rescue",
    "357": "Extrication of victim(s) from machinery",
    "360": "Water & ice-related rescue, other",
    "361": "Swimming/recreational water areas rescue",
    "362": "Ice rescue",
    "363": "Swift water rescue",
    "364": "Surf rescue",
    "365": "Watercraft rescue",
    "370": "Electrical rescue",
    "371": "Electrocution or potential electrocution",
    "372": "Trapped by power lines",
    "381": "Rescue or EMS standby",

    # 400 Series - Hazardous Condition
    "400": "Hazardous condition, other",
    "410": "Combustible/flammable gas/liquid condition, other",
    "411": "Gasoline or other flammable liquid spill",
    "412": "Gas leak (natural gas or LPG)",
    "413": "Oil or other combustible liquid spill",
    "420": "Chemical hazard (no spill or leak)",
    "421": "Chemical hazard (no spill or leak)",
    "422": "Chemical spill or leak",
    "423": "Refrigeration leak",
    "424": "Carbon monoxide incident",
    "430": "Radioactive condition, other",
    "431": "Radiation leak, radioactive material",
    "440": "Electrical wiring/equipment problem, other",
    "441": "Heat from short circuit (wiring), defective/worn",
    "442": "Overheated motor",
    "443": "Breakdown of light ballast",
    "444": "Power line down",
    "445": "Arcing, shorted electrical equipment",
    "451": "Biological hazard, confirmed or suspected",
    "460": "Accident, potential accident, other",
    "461": "Building or structure weakened or collapsed",
    "462": "Aircraft standby",
    "463": "Vehicle accident, general cleanup",
    "471": "Explosive, bomb removal (no fire or explosion)",
    "480": "Attempted burning, illegal action, other",
    "481": "Attempt to burn",
    "482": "Threat to burn",

    # 500 Series - Service Call
    "500": "Service call, other",
    "510": "Person in distress, other",
    "511": "Lock-out",
    "512": "Ring or jewelry removal",
    "520": "Water problem, other",
    "521": "Water evacuation",
    "522": "Water or steam leak",
    "531": "Smoke or odor removal",
    "540": "Animal problem, other",
    "541": "Animal problem",
    "542": "Animal rescue",
    "550": "Public service assistance, other",
    "551": "Assist police or other governmental agency",
    "552": "Police matter",
    "553": "Public service",
    "554": "Assist invalid",
    "555": "Defective elevator, no occupants",
    "561": "Unauthorized burning",
    "571": "Cover assignment, standby, moveup",

    # 600 Series - Good Intent
    "600": "Good intent call, other",
    "611": "Dispatched & cancelled en route",
    "621": "Wrong location",
    "622": "No incident found on arrival at dispatch address",
    "631": "Authorized controlled burning",
    "632": "Prescribed fire",
    "641": "Vicinity alarm (incident in other location)",
    "650": "Steam, other gas mistaken for smoke, other",
    "651": "Smoke scare, odor of smoke",
    "652": "Steam, vapor, fog or dust thought to be smoke",
    "653": "Smoke from barbecue, tar kettle",
    "661": "EMS call, party transported by non-fire agency",
    "671": "HazMat release investigation w/no HazMat",
    "672": "Biological hazard investigation, none found",

    # 700 Series - False Alarm
    "700": "False alarm or false call, other",
    "710": "Malicious, mischievous false call, other",
    "711": "Municipal alarm system, malicious false alarm",
    "712": "Direct tie to FD, malicious false alarm",
    "713": "Telephone, malicious false alarm",
    "714": "Central station, malicious false alarm",
    "715": "Local alarm system, malicious false alarm",
    "721": "Bomb scare - no bomb",
    "730": "System malfunction, other",
    "731": "Sprinkler activation due to malfunction",
    "732": "Extinguishing system activation due to malfunction",
    "733": "Smoke detector activation due to malfunction",
    "734": "Heat detector activation due to malfunction",
    "735": "Alarm system sounded due to malfunction",
    "736": "CO detector activation due to malfunction",
    "740": "Unintentional transmission of alarm, other",
    "741": "Sprinkler activation, no fire - unintentional",
    "742": "Extinguishing system activation",
    "743": "Smoke detector activation, no fire - unintentional",
    "744": "Detector activation, no fire - unintentional",
    "745": "Alarm system activation, no fire - unintentional",
    "746": "Carbon monoxide detector activation, no CO",
    "751": "Smoke detector activation, malfunction, other",

    # 800 Series - Severe Weather
    "800": "Severe weather or natural disaster, other",
    "811": "Earthquake assessment",
    "812": "Flood assessment",
    "813": "Wind storm, tornado/hurricane assessment",
    "814": "Lightning strike (no fire)",
    "815": "Severe weather or natural disaster standby",

    # 900 Series - Special Incident
    "900": "Special type of incident, other",
    "911": "Citizen complaint",
}

ACTION_TAKEN_CODES = {
    "10": "Fire control or extinguishment, other",
    "11": "Extinguishment by fire service personnel",
    "12": "Salvage & overhaul",
    "13": "Establish fire lines (wildfire)",
    "14": "Contain fire (wildfire)",
    "15": "Confine fire (wildfire)",
    "16": "Control fire (wildfire)",
    "17": "Mop up & patrol (wildfire)",
    "21": "Search",
    "22": "Rescue, remove from harm",
    "23": "Extrication, disentanglement",
    "24": "Recover body",
    "30": "EMS & transport, other",
    "31": "Provide first aid & check for injuries",
    "32": "Provide basic life support (BLS)",
    "33": "Provide advanced life support (ALS)",
    "34": "Transport person",
    "40": "Hazardous condition, other",
    "41": "Identify, analyze hazardous materials",
    "42": "Hazmat detection, monitoring, sampling, measurement",
    "43": "Hazmat spill control & confinement",
    "44": "Hazardous materials leak control or stop",
    "45": "Remove hazard",
    "46": "Decontamination",
    "47": "Corrective action for impairment/out of service",
    "48": "Operations, other",
    "51": "Ventilation",
    "52": "Forcible entry",
    "53": "Evacuate area",
    "54": "Determine if materials are hazardous",
    "55": "Establish safe area",
    "56": "Confine the hazardous condition",
    "57": "Operate apparatus or vehicle",
    "60": "Systems and services, other",
    "61": "Restore municipal fire-protection system",
    "62": "Restore sprinkler or fire-protection system",
    "63": "Restore fire alarm system",
    "64": "Shut down system",
    "65": "Secure property",
    "66": "Remove water",
    "67": "Provide light or electrical power",
    "68": "Provide water",
    "69": "Assess damage",
    "70": "Assistance, other",
    "71": "Assist animal",
    "72": "Assist physically disabled",
    "73": "Provide manpower",
    "74": "Provide apparatus",
    "75": "Provide equipment",
    "76": "Provide water",
    "77": "Control traffic",
    "78": "Control crowd",
    "79": "Assess severe weather or natural disaster damage",
    "80": "Investigate",
    "81": "Investigate fire out on arrival",
    "82": "Notify other agencies",
    "83": "Standby",
    "84": "Enforce codes",
    "85": "Provide information to public or media",
    "86": "Investigate",
    "87": "Investigate - check for extension",
    "90": "Other action taken",
    "91": "Cancelled en route",
    "92": "Cancelled on arrival",
    "93": "Cancelled prior to response",
}

PROPERTY_USE_CODES = {
    "000": "Property use, other",
    "100": "Assembly, other",
    "110": "Fixed-use recreation places",
    "111": "Bowling establishment",
    "112": "Billiard center, pool hall",
    "113": "Electronic amusement center",
    "114": "Ice rink - Indoor",
    "115": "Roller rink",
    "116": "Swimming facility - Indoor or enclosed",
    "120": "Variable-use amusement, recreation places",
    "121": "Ballroom, gymnasium",
    "122": "Convention center, exhibition hall",
    "123": "Stadium, arena",
    "124": "Playground",
    "129": "Amusement center - Indoor",
    "130": "Places of worship, funeral parlors",
    "131": "Church, mosque, synagogue, temple, chapel",
    "134": "Funeral parlor",
    "140": "Clubs",
    "141": "Athletic/health club",
    "142": "Clubhouse",
    "143": "Yacht club",
    "144": "Casino, gambling clubs",
    "150": "Public or government",
    "151": "Library",
    "152": "Museum",
    "154": "Memorial structure, including monuments & statues",
    "155": "Courthouse",
    "160": "Eating, drinking places",
    "161": "Restaurant or cafeteria",
    "162": "Bar or nightclub",
    "170": "Passenger terminals, etc.",
    "171": "Airport passenger terminal",
    "173": "Bus station",
    "174": "Rapid transit station",
    "180": "Studio/theater",
    "181": "Studio - TV, radio, movie",
    "182": "Auditorium - Concert hall",
    "183": "Movie theater",
    "200": "Educational, other",
    "210": "Schools, non-adult",
    "211": "Pre-school",
    "213": "Elementary school, including kindergarten",
    "215": "High school/junior high/middle school",
    "241": "College/university, adult education",
    "254": "Day care, in commercial property",
    "255": "Day care, in residence, licensed",
    "256": "Day care, in residence, unlicensed",
    "300": "Health care, detention, & correction, other",
    "311": "24-hour care Nursing homes, 4+ persons",
    "321": "Mental retardation/development disability facility",
    "322": "Alcohol or substance abuse recovery center",
    "323": "Asylum, mental institution",
    "331": "Hospital - medical or psychiatric",
    "332": "Hospices",
    "340": "Clinics, doctors offices, hemodialysis center",
    "341": "Clinic, clinic-type infirmary",
    "342": "Doctor/dentist office",
    "361": "Jail, prison (not juvenile)",
    "363": "Reformatory, juvenile detention center",
    "365": "Police station",
    "400": "Residential, other",
    "419": "1 or 2 family dwelling",
    "429": "Multifamily dwelling",
    "439": "Boarding/rooming house, residential hotels",
    "449": "Hotel/motel, commercial",
    "459": "Residential board and care",
    "460": "Dormitory-type residence, other",
    "462": "Sorority house, fraternity house",
    "464": "Barracks, dormitory",
    "500": "Mercantile, business, other",
    "511": "Convenience store",
    "519": "Food and beverage sales, grocery store",
    "529": "Textile, wearing apparel sales",
    "539": "Household goods, sales, repairs",
    "549": "Specialty shop",
    "557": "Personal service, including barber & beauty shops",
    "559": "Recreational, hobby, home repair sales, pet store",
    "564": "Laundry, dry cleaning",
    "569": "Professional supplies, services",
    "571": "Service station, gas station",
    "579": "Motor vehicle or boat sales, services, repair",
    "580": "General retail, other",
    "581": "Department or discount store",
    "592": "Bank",
    "593": "Office: veterinary or research",
    "596": "Post office or mailing firms",
    "599": "Business office",
    "600": "Industrial, utility, defense, agriculture, mining",
    "610": "Energy production plant, other",
    "614": "Steam or heat-generating plant",
    "615": "Electric-generating plant",
    "629": "Laboratory or science laboratory",
    "631": "Defense, military installation",
    "635": "Computer center",
    "639": "Communications center",
    "640": "Utility or distribution system, other",
    "642": "Electrical distribution",
    "644": "Gas distribution, pipeline, gas compressor station",
    "645": "Flammable liquid distribution, pipeline",
    "647": "Water utility",
    "648": "Sanitation utility",
    "655": "Crops or orchard",
    "659": "Livestock production",
    "669": "Forest, timberland, woodland",
    "700": "Manufacturing, processing, other",
    "800": "Storage, other",
    "807": "Outside material storage area",
    "808": "Outbuilding or shed",
    "819": "Livestock, poultry storage",
    "839": "Refrigerated storage",
    "880": "Vehicle storage, other",
    "881": "Parking garage, (detached residential garage)",
    "882": "Parking garage, general vehicle",
    "888": "Fire station",
    "891": "Warehouse",
    "898": "Dock, wharf, quay, pier, or jetty",
    "899": "Residential or self-storage units",
    "900": "Outside or special property, other",
    "919": "Dump, sanitary landfill",
    "921": "Bridge, trestle",
    "926": "Outbuilding, protective shelter",
    "931": "Open land or field",
    "935": "Campsite with utilities",
    "936": "Vacant lot",
    "937": "Beach",
    "938": "Graded and cared-for plots of land",
    "940": "Water area, other",
    "941": "Open ocean, sea or tidal waters",
    "942": "Lake, river, stream",
    "943": "Pool",
    "946": "Lake, river, stream",
    "951": "Railroad right of way",
    "960": "Street, other",
    "961": "Highway or divided highway",
    "962": "Residential street, road or residential driveway",
    "963": "Street or road in commercial area",
    "965": "Vehicle parking area",
    "981": "Construction site",
    "983": "Pipeline, power line or other utility right of way",
    "984": "Industrial plant yard - not railroad",
}

AID_CODES = {
    "1": "Mutual aid received",
    "2": "Automatic aid received",
    "3": "Mutual aid given",
    "4": "Automatic aid given",
    "N": "None",
}


# =============================================================================
# DATA CLASSES
# =============================================================================

@dataclass
class Incident:
    """Core incident record combining data from multiple NFIRS record types."""
    # Identifiers
    fdid: str = ""
    state: str = ""
    incident_date: Optional[datetime] = None
    incident_number: str = ""
    exposure: str = "0"

    # Core details (from 1005)
    incident_type: str = ""
    incident_type_desc: str = ""
    mixed_use: str = ""
    aid_given_received: str = ""
    aid_desc: str = ""
    alarm_time: Optional[datetime] = None
    arrival_time: Optional[datetime] = None
    controlled_time: Optional[datetime] = None
    cleared_time: Optional[datetime] = None
    actions_taken: List[str] = field(default_factory=list)
    actions_taken_desc: str = ""
    shift: str = ""
    alarms: str = ""
    district: str = ""
    apparatus_count: str = "0"
    personnel_count: str = "0"
    suppression_apparatus: str = "0"
    suppression_personnel: str = "0"
    ems_apparatus: str = "0"
    ems_personnel: str = "0"
    other_apparatus: str = "0"
    other_personnel: str = "0"
    property_loss: str = ""
    contents_loss: str = ""
    property_use: str = ""
    property_use_desc: str = ""

    # Location (from 1010)
    location_type: str = ""
    street_number: str = ""
    street_prefix: str = ""
    street_name: str = ""
    street_type: str = ""
    street_suffix: str = ""
    apt_unit: str = ""
    city: str = ""
    state_addr: str = ""
    zip_code: str = ""
    cross_street: str = ""

    # Officers (from 1030, 1035)
    oic_first_name: str = ""
    oic_middle_name: str = ""
    oic_last_name: str = ""
    oic_rank: str = ""
    reporter_first_name: str = ""
    reporter_middle_name: str = ""
    reporter_last_name: str = ""
    reporter_rank: str = ""

    # Narrative (from 1040)
    narrative: str = ""

    # Fire details (from 1100)
    fire_spread: str = ""
    controlled_method: str = ""
    structure_type: str = ""
    fire_origin_floor: str = ""

    # Property details (from 1200)
    num_units_damaged: str = ""

    # Calculated fields
    response_time_minutes: Optional[float] = None
    on_scene_time_minutes: Optional[float] = None
    total_time_minutes: Optional[float] = None
    year: int = 0
    month: int = 0

    def calculate_times(self):
        """Calculate response times from timestamps."""
        if self.alarm_time and self.arrival_time:
            delta = self.arrival_time - self.alarm_time
            self.response_time_minutes = delta.total_seconds() / 60

        if self.arrival_time and self.controlled_time:
            delta = self.controlled_time - self.arrival_time
            self.on_scene_time_minutes = delta.total_seconds() / 60

        if self.alarm_time and self.cleared_time:
            delta = self.cleared_time - self.alarm_time
            self.total_time_minutes = delta.total_seconds() / 60

        if self.incident_date:
            self.year = self.incident_date.year
            self.month = self.incident_date.month

    @property
    def full_address(self) -> str:
        """Construct full address from components."""
        parts = []
        if self.street_number:
            parts.append(self.street_number)
        if self.street_prefix:
            parts.append(self.street_prefix)
        if self.street_name:
            parts.append(self.street_name)
        if self.street_type:
            parts.append(self.street_type)
        if self.street_suffix:
            parts.append(self.street_suffix)

        address = " ".join(parts)

        if self.apt_unit:
            address += f" #{self.apt_unit}"

        city_state = []
        if self.city:
            city_state.append(self.city)
        if self.state_addr:
            city_state.append(self.state_addr)
        if self.zip_code:
            city_state.append(self.zip_code)

        if city_state:
            address += ", " + " ".join(city_state)

        return address

    @property
    def oic_full_name(self) -> str:
        """Construct OIC full name."""
        parts = [p for p in [self.oic_first_name, self.oic_middle_name, self.oic_last_name] if p and p.strip()]
        name = " ".join(parts)
        if self.oic_rank:
            name += f" ({self.oic_rank})"
        return name

    @property
    def reporter_full_name(self) -> str:
        """Construct reporter full name."""
        parts = [p for p in [self.reporter_first_name, self.reporter_middle_name, self.reporter_last_name] if p and p.strip()]
        name = " ".join(parts)
        if self.reporter_rank:
            name += f" ({self.reporter_rank})"
        return name

    @property
    def incident_category(self) -> str:
        """Get broad incident category from incident type code."""
        if not self.incident_type:
            return "Unknown"

        try:
            code = int(self.incident_type)
            if 100 <= code < 200:
                return "Fire"
            elif 200 <= code < 300:
                return "Overpressure/Explosion"
            elif 300 <= code < 400:
                return "Rescue/EMS"
            elif 400 <= code < 500:
                return "Hazardous Condition"
            elif 500 <= code < 600:
                return "Service Call"
            elif 600 <= code < 700:
                return "Good Intent"
            elif 700 <= code < 800:
                return "False Alarm"
            elif 800 <= code < 900:
                return "Severe Weather"
            elif 900 <= code < 1000:
                return "Special Incident"
            else:
                return "Unknown"
        except ValueError:
            return "Unknown"


# =============================================================================
# PARSER
# =============================================================================

def parse_nfirs_datetime(date_str: str) -> Optional[datetime]:
    """Parse NFIRS datetime string (YYYYMMDDHHmmss or YYYYMMDD)."""
    if not date_str or date_str.strip() == "":
        return None

    date_str = date_str.strip()

    try:
        if len(date_str) == 14:
            return datetime.strptime(date_str, "%Y%m%d%H%M%S")
        elif len(date_str) == 8:
            return datetime.strptime(date_str, "%Y%m%d")
        else:
            return None
    except ValueError:
        return None


def parse_nfirs_date(date_str: str) -> Optional[datetime]:
    """Parse NFIRS date string (YYYYMMDD)."""
    if not date_str or date_str.strip() == "":
        return None

    date_str = date_str.strip()

    try:
        if len(date_str) == 8:
            return datetime.strptime(date_str, "%Y%m%d")
        else:
            return None
    except ValueError:
        return None


def safe_get(fields: List[str], index: int, default: str = "") -> str:
    """Safely get field value from list."""
    if index < len(fields):
        return fields[index].strip()
    return default


def parse_actions_taken(actions_str: str) -> tuple:
    """Parse semicolon-separated action codes."""
    if not actions_str:
        return [], ""

    codes = [c.strip() for c in actions_str.split(";") if c.strip()]
    descriptions = []

    for code in codes:
        desc = ACTION_TAKEN_CODES.get(code, f"Unknown ({code})")
        descriptions.append(desc)

    return codes, "; ".join(descriptions)


def parse_nfirs_file(filepath: str) -> Dict[str, Incident]:
    """Parse a single NFIRS text file and return dict of incidents keyed by unique ID."""
    incidents = {}
    current_incident_key = None

    with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
        for line_num, line in enumerate(f, 1):
            line = line.strip()
            if not line:
                continue

            # Split by caret delimiter
            fields = line.split('^')

            if len(fields) < 6:
                continue

            # First line header check
            if fields[0] == '' and len(fields) >= 2 and 'USFADET' in fields[1]:
                continue

            # Get common fields
            fdid = safe_get(fields, 0)
            state = safe_get(fields, 1)
            date_str = safe_get(fields, 2)
            incident_number = safe_get(fields, 3)
            exposure = safe_get(fields, 4)
            record_type = safe_get(fields, 5)

            if not record_type or not fdid:
                continue

            # Create unique incident key
            incident_key = f"{fdid}-{state}-{date_str}-{incident_number}-{exposure}"

            # Handle different record types
            if record_type == "1000":
                # Header record - create new incident if needed
                if incident_key not in incidents:
                    incident = Incident()
                    incident.fdid = fdid
                    incident.state = state
                    incident.incident_date = parse_nfirs_date(date_str)
                    incident.incident_number = incident_number
                    incident.exposure = exposure
                    incidents[incident_key] = incident
                current_incident_key = incident_key

            elif record_type == "1005":
                # Basic incident details
                if incident_key not in incidents:
                    incident = Incident()
                    incident.fdid = fdid
                    incident.state = state
                    incident.incident_date = parse_nfirs_date(date_str)
                    incident.incident_number = incident_number
                    incident.exposure = exposure
                    incidents[incident_key] = incident

                incident = incidents[incident_key]
                current_incident_key = incident_key

                # Parse 1005 fields
                incident.incident_type = safe_get(fields, 7)
                incident.incident_type_desc = INCIDENT_TYPE_CODES.get(
                    incident.incident_type,
                    f"Unknown type ({incident.incident_type})" if incident.incident_type else "Unknown"
                )
                incident.mixed_use = safe_get(fields, 8)
                incident.aid_given_received = safe_get(fields, 9)
                incident.aid_desc = AID_CODES.get(incident.aid_given_received, "")

                incident.alarm_time = parse_nfirs_datetime(safe_get(fields, 10))
                incident.arrival_time = parse_nfirs_datetime(safe_get(fields, 11))
                incident.controlled_time = parse_nfirs_datetime(safe_get(fields, 12))
                incident.cleared_time = parse_nfirs_datetime(safe_get(fields, 13))

                # Actions taken (field may be at different positions)
                actions_str = safe_get(fields, 17)
                incident.actions_taken, incident.actions_taken_desc = parse_actions_taken(actions_str)

                # Personnel/apparatus counts
                incident.shift = safe_get(fields, 18)
                incident.alarms = safe_get(fields, 19)
                incident.district = safe_get(fields, 20)

                # Apparatus and personnel
                incident.suppression_apparatus = safe_get(fields, 21) or "0"
                incident.suppression_personnel = safe_get(fields, 22) or "0"
                incident.ems_apparatus = safe_get(fields, 23) or "0"
                incident.ems_personnel = safe_get(fields, 24) or "0"
                incident.other_apparatus = safe_get(fields, 25) or "0"
                incident.other_personnel = safe_get(fields, 26) or "0"

                # Property loss - try multiple positions
                incident.property_loss = safe_get(fields, 28) or safe_get(fields, 27)
                incident.contents_loss = safe_get(fields, 29) or safe_get(fields, 28)

                # Property use code - at end of record
                prop_use = safe_get(fields, -2) if len(fields) > 2 else ""
                if prop_use and prop_use.isdigit() and len(prop_use) == 3:
                    incident.property_use = prop_use
                    incident.property_use_desc = PROPERTY_USE_CODES.get(prop_use, f"Unknown ({prop_use})")

                incident.calculate_times()

            elif record_type == "1010":
                # Location data
                if incident_key in incidents:
                    incident = incidents[incident_key]

                    incident.location_type = safe_get(fields, 8)
                    incident.street_number = safe_get(fields, 9)
                    incident.street_prefix = safe_get(fields, 10)
                    incident.street_name = safe_get(fields, 11)
                    incident.street_type = safe_get(fields, 12)
                    incident.street_suffix = safe_get(fields, 13)
                    incident.apt_unit = safe_get(fields, 14)
                    incident.city = safe_get(fields, 15)
                    incident.state_addr = safe_get(fields, 16)
                    incident.zip_code = safe_get(fields, 17)
                    incident.cross_street = safe_get(fields, 18)

            elif record_type == "1030":
                # Officer in Charge
                if incident_key in incidents:
                    incident = incidents[incident_key]

                    incident.oic_first_name = safe_get(fields, 8)
                    incident.oic_middle_name = safe_get(fields, 9)
                    incident.oic_last_name = safe_get(fields, 10)
                    incident.oic_rank = safe_get(fields, 11)

            elif record_type == "1035":
                # Member Making Report
                if incident_key in incidents:
                    incident = incidents[incident_key]

                    incident.reporter_first_name = safe_get(fields, 8)
                    incident.reporter_middle_name = safe_get(fields, 9)
                    incident.reporter_last_name = safe_get(fields, 10)
                    incident.reporter_rank = safe_get(fields, 11)

            elif record_type == "1040":
                # Narrative
                if incident_key in incidents:
                    incident = incidents[incident_key]
                    narrative = safe_get(fields, 7)
                    if narrative:
                        incident.narrative = narrative

            elif record_type == "1100":
                # Fire module basic
                if incident_key in incidents:
                    incident = incidents[incident_key]
                    incident.fire_spread = safe_get(fields, 7)
                    incident.controlled_method = safe_get(fields, 8)

            elif record_type == "1200":
                # Structure fire module
                if incident_key in incidents:
                    incident = incidents[incident_key]
                    # Basic property information
                    incident.num_units_damaged = safe_get(fields, 7)

    return incidents


def parse_all_files(data_dir: str) -> List[Incident]:
    """Parse all NFIRS files in directory and return list of incidents."""
    all_incidents = {}

    data_path = Path(data_dir)
    txt_files = list(data_path.glob("*.txt"))

    print(f"\nFound {len(txt_files)} NFIRS data files to process...")

    for filepath in sorted(txt_files):
        print(f"  Processing: {filepath.name}")
        file_incidents = parse_nfirs_file(str(filepath))

        # Merge into all incidents (avoid duplicates)
        for key, incident in file_incidents.items():
            if key not in all_incidents:
                all_incidents[key] = incident

    # Convert to list and sort by date
    incidents_list = list(all_incidents.values())
    incidents_list.sort(key=lambda x: (x.incident_date or datetime.min, x.incident_number))

    print(f"\nTotal unique incidents parsed: {len(incidents_list)}")

    return incidents_list


# =============================================================================
# EXCEL WRITER
# =============================================================================

def format_datetime(dt: Optional[datetime]) -> str:
    """Format datetime for display."""
    if dt is None:
        return ""
    return dt.strftime("%m/%d/%Y %I:%M %p")


def format_date(dt: Optional[datetime]) -> str:
    """Format date for display."""
    if dt is None:
        return ""
    return dt.strftime("%m/%d/%Y")


def format_time(dt: Optional[datetime]) -> str:
    """Format time only for display."""
    if dt is None:
        return ""
    return dt.strftime("%I:%M %p")


def format_minutes(minutes: Optional[float]) -> str:
    """Format minutes for display."""
    if minutes is None:
        return ""
    if minutes < 0:
        return ""
    hours = int(minutes // 60)
    mins = int(minutes % 60)
    if hours > 0:
        return f"{hours}h {mins}m"
    return f"{mins}m"


def apply_header_style(ws, row_num: int):
    """Apply styling to header row."""
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    for cell in ws[row_num]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border


def auto_adjust_column_widths(ws, min_width: int = 10, max_width: int = 50):
    """Auto-adjust column widths based on content."""
    for column in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)

        for cell in column:
            try:
                if cell.value:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
            except:
                pass

        adjusted_width = min(max(max_length + 2, min_width), max_width)
        ws.column_dimensions[column_letter].width = adjusted_width


def add_autofilter(ws, last_col: int):
    """Add autofilter to worksheet."""
    last_col_letter = get_column_letter(last_col)
    ws.auto_filter.ref = f"A1:{last_col_letter}{ws.max_row}"


def create_all_incidents_sheet(wb: Workbook, incidents: List[Incident]):
    """Create main incidents sheet with all data."""
    ws = wb.active
    ws.title = "All Incidents"

    # Define columns
    headers = [
        "Incident #", "Date", "Year", "Month", "Day of Week",
        "Alarm Time", "Arrival Time", "Cleared Time",
        "Response Time", "Total Time",
        "Incident Type Code", "Incident Type", "Category",
        "Address", "City", "Cross Street/Landmark",
        "OIC", "Report By",
        "Aid Given/Received",
        "Personnel", "Apparatus",
        "Property Loss ($)", "Contents Loss ($)",
        "Property Use",
        "Actions Taken",
        "Narrative"
    ]

    # Write headers
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    # Write data
    for row_num, incident in enumerate(incidents, 2):
        day_of_week = incident.incident_date.strftime("%A") if incident.incident_date else ""

        row_data = [
            incident.incident_number,
            format_date(incident.incident_date),
            incident.year if incident.year else "",
            incident.month if incident.month else "",
            day_of_week,
            format_time(incident.alarm_time),
            format_time(incident.arrival_time),
            format_time(incident.cleared_time),
            format_minutes(incident.response_time_minutes),
            format_minutes(incident.total_time_minutes),
            incident.incident_type,
            incident.incident_type_desc,
            incident.incident_category,
            incident.full_address,
            incident.city,
            incident.cross_street,
            incident.oic_full_name,
            incident.reporter_full_name,
            incident.aid_desc,
            incident.personnel_count,
            incident.apparatus_count,
            incident.property_loss if incident.property_loss else "",
            incident.contents_loss if incident.contents_loss else "",
            incident.property_use_desc,
            incident.actions_taken_desc,
            incident.narrative[:1000] if incident.narrative else ""  # Truncate long narratives
        ]

        for col, value in enumerate(row_data, 1):
            ws.cell(row=row_num, column=col, value=value)

    # Formatting
    auto_adjust_column_widths(ws)
    add_autofilter(ws, len(headers))
    ws.freeze_panes = "A2"


def create_summary_by_year_sheet(wb: Workbook, incidents: List[Incident]):
    """Create summary by year sheet."""
    ws = wb.create_sheet("Summary by Year")

    # Aggregate data by year and category
    year_data = defaultdict(lambda: defaultdict(int))
    categories = set()

    for incident in incidents:
        if incident.year:
            year_data[incident.year][incident.incident_category] += 1
            year_data[incident.year]["Total"] += 1
            categories.add(incident.incident_category)

    categories = sorted(categories)

    # Headers
    headers = ["Year"] + categories + ["Total"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    # Data rows
    for row_num, year in enumerate(sorted(year_data.keys()), 2):
        ws.cell(row=row_num, column=1, value=year)
        for col, category in enumerate(categories, 2):
            ws.cell(row=row_num, column=col, value=year_data[year][category])
        ws.cell(row=row_num, column=len(categories) + 2, value=year_data[year]["Total"])

    # Grand total row
    total_row = len(year_data) + 2
    ws.cell(row=total_row, column=1, value="Grand Total")
    for col, category in enumerate(categories, 2):
        total = sum(year_data[year][category] for year in year_data)
        ws.cell(row=total_row, column=col, value=total)
    grand_total = sum(year_data[year]["Total"] for year in year_data)
    ws.cell(row=total_row, column=len(categories) + 2, value=grand_total)

    # Format total row
    for cell in ws[total_row]:
        cell.font = Font(bold=True)

    auto_adjust_column_widths(ws)


def create_summary_by_type_sheet(wb: Workbook, incidents: List[Incident]):
    """Create summary by incident type sheet."""
    ws = wb.create_sheet("Summary by Type")

    # Aggregate data by incident type
    type_counts = defaultdict(lambda: {"count": 0, "description": "", "category": ""})

    for incident in incidents:
        if incident.incident_type:
            type_counts[incident.incident_type]["count"] += 1
            type_counts[incident.incident_type]["description"] = incident.incident_type_desc
            type_counts[incident.incident_type]["category"] = incident.incident_category

    # Headers
    headers = ["Type Code", "Description", "Category", "Count", "Percentage"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    # Sort by count descending
    sorted_types = sorted(type_counts.items(), key=lambda x: x[1]["count"], reverse=True)
    total_count = sum(t[1]["count"] for t in sorted_types)

    # Data rows
    for row_num, (type_code, data) in enumerate(sorted_types, 2):
        percentage = (data["count"] / total_count * 100) if total_count > 0 else 0
        ws.cell(row=row_num, column=1, value=type_code)
        ws.cell(row=row_num, column=2, value=data["description"])
        ws.cell(row=row_num, column=3, value=data["category"])
        ws.cell(row=row_num, column=4, value=data["count"])
        ws.cell(row=row_num, column=5, value=f"{percentage:.1f}%")

    auto_adjust_column_widths(ws)
    add_autofilter(ws, len(headers))


def create_summary_by_officer_sheet(wb: Workbook, incidents: List[Incident]):
    """Create summary by officer sheet."""
    ws = wb.create_sheet("Summary by Officer")

    # Aggregate data by OIC
    officer_counts = defaultdict(int)

    for incident in incidents:
        oic = incident.oic_full_name.strip()
        if oic:
            officer_counts[oic] += 1
        else:
            officer_counts["(Not recorded)"] += 1

    # Headers
    headers = ["Officer", "Incident Count", "Percentage"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    # Sort by count descending
    sorted_officers = sorted(officer_counts.items(), key=lambda x: x[1], reverse=True)
    total_count = sum(c for _, c in sorted_officers)

    # Data rows
    for row_num, (officer, count) in enumerate(sorted_officers, 2):
        percentage = (count / total_count * 100) if total_count > 0 else 0
        ws.cell(row=row_num, column=1, value=officer)
        ws.cell(row=row_num, column=2, value=count)
        ws.cell(row=row_num, column=3, value=f"{percentage:.1f}%")

    auto_adjust_column_widths(ws)


def create_response_times_sheet(wb: Workbook, incidents: List[Incident]):
    """Create response times analysis sheet."""
    ws = wb.create_sheet("Response Times")

    # Aggregate response times by year
    year_times = defaultdict(list)

    for incident in incidents:
        if incident.year and incident.response_time_minutes is not None:
            if 0 <= incident.response_time_minutes <= 120:  # Filter outliers
                year_times[incident.year].append(incident.response_time_minutes)

    # Headers
    headers = ["Year", "Incidents with Response Time", "Avg Response (min)", "Min Response (min)", "Max Response (min)"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    # Data rows
    for row_num, year in enumerate(sorted(year_times.keys()), 2):
        times = year_times[year]
        avg_time = sum(times) / len(times) if times else 0
        min_time = min(times) if times else 0
        max_time = max(times) if times else 0

        ws.cell(row=row_num, column=1, value=year)
        ws.cell(row=row_num, column=2, value=len(times))
        ws.cell(row=row_num, column=3, value=round(avg_time, 1))
        ws.cell(row=row_num, column=4, value=round(min_time, 1))
        ws.cell(row=row_num, column=5, value=round(max_time, 1))

    auto_adjust_column_widths(ws)


def create_fire_details_sheet(wb: Workbook, incidents: List[Incident]):
    """Create fire-specific details sheet."""
    ws = wb.create_sheet("Fire Details")

    # Filter to fire incidents only
    fire_incidents = [i for i in incidents if i.incident_category == "Fire"]

    # Headers
    headers = [
        "Incident #", "Date", "Year", "Type", "Description",
        "Address", "City",
        "OIC", "Personnel",
        "Property Loss ($)", "Contents Loss ($)",
        "Response Time", "Total Time",
        "Narrative (excerpt)"
    ]

    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    # Data rows
    for row_num, incident in enumerate(fire_incidents, 2):
        row_data = [
            incident.incident_number,
            format_date(incident.incident_date),
            incident.year if incident.year else "",
            incident.incident_type,
            incident.incident_type_desc,
            incident.full_address,
            incident.city,
            incident.oic_full_name,
            incident.personnel_count,
            incident.property_loss if incident.property_loss else "",
            incident.contents_loss if incident.contents_loss else "",
            format_minutes(incident.response_time_minutes),
            format_minutes(incident.total_time_minutes),
            incident.narrative[:500] if incident.narrative else ""
        ]

        for col, value in enumerate(row_data, 1):
            ws.cell(row=row_num, column=col, value=value)

    auto_adjust_column_widths(ws)
    add_autofilter(ws, len(headers))
    ws.freeze_panes = "A2"


def create_monthly_trends_sheet(wb: Workbook, incidents: List[Incident]):
    """Create monthly trends sheet."""
    ws = wb.create_sheet("Monthly Trends")

    # Aggregate by month across all years
    month_counts = defaultdict(int)
    month_names = [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December"
    ]

    for incident in incidents:
        if incident.month:
            month_counts[incident.month] += 1

    # Headers
    headers = ["Month", "Incident Count", "Percentage", "Avg per Year"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    apply_header_style(ws, 1)

    total_count = sum(month_counts.values())
    years = len(set(i.year for i in incidents if i.year))
    years = max(years, 1)  # Avoid division by zero

    # Data rows
    for month_num in range(1, 13):
        count = month_counts[month_num]
        percentage = (count / total_count * 100) if total_count > 0 else 0
        avg_per_year = count / years

        ws.cell(row=month_num + 1, column=1, value=month_names[month_num - 1])
        ws.cell(row=month_num + 1, column=2, value=count)
        ws.cell(row=month_num + 1, column=3, value=f"{percentage:.1f}%")
        ws.cell(row=month_num + 1, column=4, value=round(avg_per_year, 1))

    auto_adjust_column_widths(ws)


def create_excel_report(incidents: List[Incident], output_path: str):
    """Create the complete Excel report."""
    print(f"\nCreating Excel report...")

    wb = Workbook()

    print("  - Creating All Incidents sheet...")
    create_all_incidents_sheet(wb, incidents)

    print("  - Creating Summary by Year sheet...")
    create_summary_by_year_sheet(wb, incidents)

    print("  - Creating Summary by Type sheet...")
    create_summary_by_type_sheet(wb, incidents)

    print("  - Creating Summary by Officer sheet...")
    create_summary_by_officer_sheet(wb, incidents)

    print("  - Creating Response Times sheet...")
    create_response_times_sheet(wb, incidents)

    print("  - Creating Fire Details sheet...")
    create_fire_details_sheet(wb, incidents)

    print("  - Creating Monthly Trends sheet...")
    create_monthly_trends_sheet(wb, incidents)

    # Save workbook
    wb.save(output_path)
    print(f"\nReport saved to: {output_path}")


# =============================================================================
# MAIN
# =============================================================================

def main():
    """Main entry point."""
    print("=" * 60)
    print("NFIRS Data Converter")
    print("=" * 60)

    # Paths
    script_dir = Path(__file__).parent
    data_dir = script_dir / "NFIRS_HISTORICAL_DATA_DUMP"
    output_dir = script_dir / "output"

    # Create output directory if needed
    output_dir.mkdir(exist_ok=True)

    # Output filename with date
    today = datetime.now().strftime("%Y-%m-%d")
    output_file = output_dir / f"NFIRS_Report_{today}.xlsx"

    # Check data directory exists
    if not data_dir.exists():
        print(f"\nError: Data directory not found: {data_dir}")
        print("Please ensure NFIRS data files are in the NFIRS_HISTORICAL_DATA_DUMP folder.")
        return 1

    # Parse all files
    incidents = parse_all_files(str(data_dir))

    if not incidents:
        print("\nNo incidents found in data files.")
        return 1

    # Generate report
    create_excel_report(incidents, str(output_file))

    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Total incidents processed: {len(incidents)}")

    years = sorted(set(i.year for i in incidents if i.year))
    if years:
        print(f"Date range: {min(years)} - {max(years)}")

    # Category breakdown
    categories = defaultdict(int)
    for incident in incidents:
        categories[incident.incident_category] += 1

    print("\nIncidents by category:")
    for category, count in sorted(categories.items(), key=lambda x: x[1], reverse=True):
        print(f"  {category}: {count}")

    print("\n" + "=" * 60)
    print("Done!")
    print("=" * 60)

    return 0


if __name__ == "__main__":
    exit(main())
