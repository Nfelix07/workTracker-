/**
 * ============================================================================
 * CONFIG.GS - ASU Process Engineering Tracker Configuration
 * ============================================================================
 *
 * Purpose: Central configuration file containing all constants, settings,
 *          plant data, zone definitions, and system parameters.
 *
 * Version: 1.0
 * Date: November 29, 2025
 *
 * IMPORTANT: This file must be loaded first. All other modules depend on it.
 *
 * ============================================================================
 */
// =============================================================================
// SHEET NAMES
// =============================================================================
/**
 * Sheet name constants
 * @constant {Object}
 */
const SHEET_NAMES = {
    MAIN_TRACKER: 'Action Tracker', // Updated to match actual sheet name
    ACTION_TRACKER: 'Action Tracker', // Alias for Phase 2 compatibility
    EAST_ZONE: 'East Zone Tracker',
    CENTRAL_ZONE: 'Central Zone Tracker',
    SOUTH_ZONE: 'South Zone Tracker',
    WEST_ZONE: 'West Zone Tracker',
    // ZONE_* aliases for SetupScript.gs compatibility
    ZONE_EAST: 'East Zone Tracker',
    ZONE_CENTRAL: 'Central Zone Tracker',
    ZONE_SOUTH: 'South Zone Tracker',
    ZONE_WEST: 'West Zone Tracker',
    DASHBOARD: 'Dashboard',
    REFERENCE_DATA: 'Reference Data',
    SYSTEM_SETTINGS: 'System Settings',
    CHANGE_LOG: 'Change Log',
    ARCHIVE: 'Archive',
    MEETING_LOG: 'Meeting Log',
    PERSONNEL: 'Personnel Directory'
};
/**
 * Zone sheet mapping
 * @constant {Object}
 */
const ZONE_SHEETS = {
    'East': SHEET_NAMES.EAST_ZONE,
    'Central': SHEET_NAMES.CENTRAL_ZONE,
    'South': SHEET_NAMES.SOUTH_ZONE,
    'West': SHEET_NAMES.WEST_ZONE
};
// =============================================================================
// PLANT CONFIGURATION (20 Plants)
// =============================================================================
/**
 * Complete plant configuration
 * @constant {Object}
 */
const PLANTS = {
    // East Zone (8 plants)
    BERK: { name: 'Berkeley', code: 'BERK', zone: 'East' },
    BOZR: { name: 'Bozrah', code: 'BOZR', zone: 'East' },
    DURH: { name: 'Durham/Cree', code: 'DURH', zone: 'East' },
    FAIR: { name: 'Fairless Hills', code: 'FAIR', zone: 'East' },
    MEBA: { name: 'Mebane', code: 'MEBA', zone: 'East' },
    NEWB: { name: 'New Bern', code: 'NEWB', zone: 'East' },
    RIDG: { name: 'Ridgeway', code: 'RIDG', zone: 'East' },
    WAYN: { name: 'Waynesboro', code: 'WAYN', zone: 'East' },
    // Central Zone (6 plants)
    CHIC: { name: 'Chicago Heights', code: 'CHIC', zone: 'Central' },
    CLAR: { name: 'Clarksville', code: 'CLAR', zone: 'Central' },
    COTT: { name: 'Cottage Grove', code: 'COTT', zone: 'Central' },
    MADI: { name: 'Madison', code: 'MADI', zone: 'Central' },
    MINO: { name: 'Minooka', code: 'MINO', zone: 'Central' },
    NEWC: { name: 'New Carlisle', code: 'NEWC', zone: 'Central' },
    // South Zone (3 plants)
    JEFF: { name: 'Jefferson', code: 'JEFF', zone: 'South' },
    OKLA: { name: 'Oklahoma City', code: 'OKLA', zone: 'South' },
    ORLA: { name: 'Orlando', code: 'ORLA', zone: 'South' },
    // West Zone (3 plants)
    DENV: { name: 'Denver', code: 'DENV', zone: 'West' },
    MCMI: { name: 'McMinnville', code: 'MCMI', zone: 'West' },
    TUCS: { name: 'Tucson', code: 'TUCS', zone: 'West' }
};
/**
 * Plant name to code mapping
 * @constant {Object}
 */
const PLANT_CODES = {
    'Berkeley': 'BERK',
    'Bozrah': 'BOZR',
    'Durham/Cree': 'DURH',
    'Fairless Hills': 'FAIR',
    'Mebane': 'MEBA',
    'New Bern': 'NEWB',
    'Ridgeway': 'RIDG',
    'Waynesboro': 'WAYN',
    'Chicago Heights': 'CHIC',
    'Clarksville': 'CLAR',
    'Cottage Grove': 'COTT',
    'Madison': 'MADI',
    'Minooka': 'MINO',
    'New Carlisle': 'NEWC',
    'Jefferson': 'JEFF',
    'Oklahoma City': 'OKLA',
    'Orlando': 'ORLA',
    'Denver': 'DENV',
    'McMinnville': 'MCMI',
    'Tucson': 'TUCS'
};
/**
 * Plant code to name mapping (for action ID prefix resolution)
 * @constant {Object}
 */
const PLANT_PREFIXES = Object.fromEntries(
    Object.entries(PLANTS).map(([code, p]) => [code, p.name])
);
/**
 * Plant lists by zone (alphabetical)
 * @constant {Object}
 */
const PLANTS_BY_ZONE = {
    East: ['Berkeley', 'Bozrah', 'Durham/Cree', 'Fairless Hills', 'Mebane', 'New Bern', 'Ridgeway', 'Waynesboro'],
    Central: ['Chicago Heights', 'Clarksville', 'Cottage Grove', 'Madison', 'Minooka', 'New Carlisle'],
    South: ['Jefferson', 'Oklahoma City', 'Orlando'],
    West: ['Denver', 'McMinnville', 'Tucson']
};
/**
 * All plants alphabetically
 * @constant {Array}
 */
const ALL_PLANTS = [
    'Berkeley', 'Bozrah', 'Chicago Heights', 'Clarksville', 'Cottage Grove',
    'Denver', 'Durham/Cree', 'Fairless Hills', 'Jefferson', 'Madison',
    'McMinnville', 'Mebane', 'Minooka', 'New Bern', 'New Carlisle',
    'Oklahoma City', 'Orlando', 'Ridgeway', 'Tucson', 'Waynesboro'
];
// =============================================================================
// ZONE CONFIGURATION
// =============================================================================
/**
 * Zone configuration with colors
 * @constant {Object}
 */
const ZONES = {
    East: {
        name: 'East',
        sheetName: SHEET_NAMES.EAST_ZONE,
        primaryColor: '#006272',
        color: '#006272', // Alias for SetupScript.gs compatibility
        backgroundColor: '#E6F2F3',
        textColor: '#006272',
        plantCount: 8
    },
    Central: {
        name: 'Central',
        sheetName: SHEET_NAMES.CENTRAL_ZONE,
        primaryColor: '#B85C38',
        color: '#B85C38', // Alias for SetupScript.gs compatibility
        backgroundColor: '#F5EBE6',
        textColor: '#B85C38',
        plantCount: 6
    },
    South: {
        name: 'South',
        sheetName: SHEET_NAMES.SOUTH_ZONE,
        primaryColor: '#2D5A3D',
        color: '#2D5A3D', // Alias for SetupScript.gs compatibility
        backgroundColor: '#E8F0EA',
        textColor: '#2D5A3D',
        plantCount: 3
    },
    West: {
        name: 'West',
        sheetName: SHEET_NAMES.WEST_ZONE,
        primaryColor: '#5C4B7A',
        color: '#5C4B7A', // Alias for SetupScript.gs compatibility
        backgroundColor: '#ECEAF0',
        textColor: '#5C4B7A',
        plantCount: 3
    }
};
/**
 * All zone names
 * @constant {Array}
 */
const ALL_ZONES = ['East', 'Central', 'South', 'West'];
// =============================================================================
// CATEGORY TYPES & SUB-CATEGORIES
// =============================================================================
/**
 * Legacy issue category types (used historically in Action Tracker / forms)
 * @constant {Array<string>}
 */
const LEGACY_CATEGORIES = [
    'Instrumentation',
    'Equipment',
    'Valve',
    'Process',
    'Quality',
    'Communication',
    'Maintenance',
    'Upset/Shutdown',
    'Controls',
    'TAR/Outage',
    'Optimization'
];
/**
 * Equipment taxonomy category types (from ROCC_Equipment_Taxonomy.xlsx)
 * @constant {Array<string>}
 */
const EQUIPMENT_TAXONOMY_CATEGORIES = [
    'Auxiliary Systems',
    'Cryogenic Systems',
    'Rotating Equipment',
    'Safety Systems',
    'Stationary Equipment'
    // NOTE: Taxonomy also includes Instrumentation and Valves; those are merged into legacy keys below.
];
/**
 * Final category type list used by forms: legacy + taxonomy (deduped; "Valves" merged into "Valve")
 * @constant {Array<string>}
 */
const CATEGORIES = [
    ...LEGACY_CATEGORIES,
    ...EQUIPMENT_TAXONOMY_CATEGORIES
];
/**
 * Legacy sub-categories by category type
 * @constant {Record<string, string[]>}
 */
const LEGACY_SUB_CATEGORIES = {
    'Instrumentation': [
        'Transmitter',
        'Analyzer',
        'Flow Meter',
        'Level Indicator',
        'Pressure Gauge',
        'Temperature Sensor',
        'Control Valve',
        'Other'
    ],
    'Equipment': [
        'Compressor',
        'Pump',
        'Heat Exchanger',
        'Column',
        'Vessel',
        'Fan/Blower',
        'Motor',
        'Turbine',
        'Other'
    ],
    'Valve': [
        'Control Valve',
        'Block Valve',
        'Check Valve',
        'Relief Valve',
        'Butterfly Valve',
        'Ball Valve',
        'Other'
    ],
    'Process': [
        'Flow Issue',
        'Temperature Issue',
        'Pressure Issue',
        'Level Issue',
        'Quality Issue',
        'Efficiency',
        'Other'
    ],
    'Quality': [
        'Product Purity',
        'Contamination',
        'Off-Spec Product',
        'Sampling',
        'Lab Analysis',
        'Other'
    ],
    'Communication': [
        'Shift Handoff',
        'Documentation',
        'Training',
        'Procedure',
        'Notification',
        'Other'
    ],
    'Maintenance': [
        'Preventive',
        'Corrective',
        'Predictive',
        'Emergency',
        'Calibration',
        'Other'
    ],
    'Upset/Shutdown': [
        'Planned Shutdown',
        'Unplanned Shutdown',
        'Trip',
        'Startup Issue',
        'Load Change',
        'Other'
    ],
    'Controls': [
        'DCS',
        'PLC',
        'HMI',
        'Interlock',
        'Alarm',
        'Logic',
        'Other'
    ],
    'TAR/Outage': [
        'TAR Planning',
        'Outage Planning',
        'Scope/Worklist',
        'Execution',
        'Post-Outage',
        'Other'
    ],
    'Optimization': [
        'Energy',
        'Reliability',
        'Capacity',
        'Purity',
        'Cost',
        'Other'
    ]
};
/**
 * Equipment taxonomy sub-categories by category type (from ROCC_Equipment_Taxonomy.xlsx)
 * NOTE: "Valves" is merged into legacy "Valve".
 * @constant {Record<string, string[]>}
 */
const EQUIPMENT_TAXONOMY_SUB_CATEGORIES = {
    'Auxiliary Systems': [
        'Dryer',
        'Instrument Air',
        'Lube Oil System',
        'Plant Air',
        'Purge System',
        'Seal Gas',
        'Other'
    ],
    'Cryogenic Systems': [
        'Cold Box',
        'Dewar',
        'GAR',
        'GOX',
        'HP GAN',
        'JT Valve',
        'LAR System',
        'LIN System',
        'LOX System',
        'LP GAN',
        'MP GAN',
        'Storage Tank',
        'Vaporizer',
        'Other'
    ],
    'Instrumentation': [
        'Analyzer Controller',
        'Analyzer Indicator',
        'Flow Controller',
        'Flow Indicator',
        'Flow Switch',
        'Flow Valve',
        'Hand Controller',
        'Level Controller',
        'Level Indicator',
        'Level Switch',
        'Position',
        'Pressure Controller',
        'Pressure Differential',
        'Pressure Indicator',
        'Pressure Switch',
        'Pressure Valve',
        'Ratio Controller',
        'Speed Indicator',
        'Temperature Controller',
        'Temperature Differential',
        'Temperature Indicator',
        'Temperature Switch',
        'Vibration',
        'Weight',
        'Other'
    ],
    'Rotating Equipment': [
        'Blower',
        'Booster Compressor',
        'Cold Turbine',
        'Cryogenic Pump',
        'Fan',
        'Feed Compressor',
        'Generic Compressor',
        'Main Air Compressor',
        'Motor',
        'Product Compressor',
        'Pump',
        'Recycle Compressor',
        'Turbo Expander',
        'Warm Turbine',
        'Other'
    ],
    'Safety Systems': [
        'Emergency Shutdown',
        'Fire & Gas',
        'ODH Monitor',
        'SIS/SIF',
        'Other'
    ],
    'Stationary Equipment': [
        'Adsorber Bed',
        'Aftercooler',
        'Argon Column',
        'Chiller',
        'Condenser',
        'Cooling Tower',
        'Filter',
        'HP Column',
        'Heat Exchanger',
        'LP Column',
        'Reboiler',
        'Separator',
        'Subcooler',
        'Tank',
        'Vessel',
        'Other'
    ],
    // Merge into legacy 'Valve'
    'Valve': [
        'Ball Valve',
        'Block Valve',
        'Butterfly Valve',
        'Check Valve',
        'Control Valve',
        'Emergency Isolation',
        'Flow Control Valve',
        'Gate Valve',
        'Hand Valve',
        'Level Control Valve',
        'Motor Operated Valve',
        'Pressure Control Valve',
        'Safety Relief Valve',
        'Solenoid Valve',
        'Temperature Control Valve',
        'Other'
    ]
};
/**
 * Final sub-category mapping used by forms (legacy + taxonomy merged; de-duped; "Other" kept last).
 * @constant {Record<string, string[]>}
 */
const SUB_CATEGORIES = (() => {
    const merged = {};
    const add = (category, list) => {
        if (!category)
            return;
        if (!Array.isArray(list))
            return;
        if (!merged[category])
            merged[category] = [];
        list.forEach((v) => {
            const s = String(v || '').trim();
            if (!s)
                return;
            if (!merged[category].includes(s))
                merged[category].push(s);
        });
        // Keep "Other" at the end if present
        if (merged[category].includes('Other')) {
            merged[category] = merged[category].filter(x => x !== 'Other').concat(['Other']);
        }
    };
    Object.entries(LEGACY_SUB_CATEGORIES).forEach(([cat, list]) => add(cat, list));
    Object.entries(EQUIPMENT_TAXONOMY_SUB_CATEGORIES).forEach(([cat, list]) => add(cat, list));
    // Ensure every category has a key (even if empty)
    CATEGORIES.forEach(cat => {
        if (!merged[cat])
            merged[cat] = [];
    });
    return merged;
})();
// =============================================================================
// SAFETY MOMENTS - ASU OPERATIONS SPECIFIC
// =============================================================================
/**
 * Safety Moments for ASU Operations
 * Displayed at the start of meetings to promote safety culture
 * @constant {Array<Object>}
 */
const SAFETY_MOMENTS = [
    // Oxygen Hazards
    {
        category: 'Oxygen Hazards',
        title: 'Oxygen Enrichment Awareness',
        content: 'Oxygen-enriched atmospheres (>23.5%) greatly increase fire risk. Never use oxygen to purge equipment, cool off, or dust clothing. Even materials that don\'t normally burn can ignite in oxygen-enriched environments.',
        keyPoints: ['Check O2 monitors before entering confined spaces', 'Never use O2 for anything other than its intended purpose', 'Know the location of O2 monitors in your area']
    },
    {
        category: 'Oxygen Hazards',
        title: 'LOX Handling Safety',
        content: 'Liquid oxygen (LOX) is extremely cold (-297°F/-183°C) and can cause severe frostbite. LOX can saturate clothing and other materials, making them highly flammable.',
        keyPoints: ['Wear proper PPE: face shield, cryogenic gloves, long sleeves', 'Allow vapor cloud to dissipate before approaching', 'Never allow LOX contact with asphalt or hydrocarbons']
    },
    // Nitrogen Hazards
    {
        category: 'Nitrogen Hazards',
        title: 'Nitrogen Asphyxiation Prevention',
        content: 'Nitrogen is odorless and colorless. It displaces oxygen without warning. A single breath in an oxygen-deficient atmosphere (<19.5%) can cause unconsciousness.',
        keyPoints: ['Always test atmosphere before entry', 'Use continuous O2 monitoring in enclosed areas', 'Know your plant\'s nitrogen vent locations']
    },
    {
        category: 'Nitrogen Hazards',
        title: 'LIN Cryogenic Safety',
        content: 'Liquid nitrogen (LIN) rapidly expands 694x when vaporized. This expansion can over-pressurize unvented containers or displace breathable atmosphere in confined spaces.',
        keyPoints: ['Never seal LIN in an unvented container', 'Ensure adequate ventilation when handling', 'Cryogenic burns require immediate medical attention']
    },
    // Argon Hazards
    {
        category: 'Argon Hazards',
        title: 'Argon Displacement Hazards',
        content: 'Argon is heavier than air and accumulates in low-lying areas, pits, and trenches. It can displace oxygen at floor level while upper atmosphere seems safe.',
        keyPoints: ['Monitor at breathing zone AND floor level', 'Never enter pits without atmospheric testing', 'Argon leaks may not be visible or audible']
    },
    // Pressure Safety
    {
        category: 'Pressure Safety',
        title: 'High Pressure System Awareness',
        content: 'ASU systems operate at various pressures, some exceeding 500 psig. Stored energy in compressed gases can be lethal if released uncontrolled.',
        keyPoints: ['Always verify depressurization before breaking containment', 'Inspect high-pressure connections regularly', 'Stand clear of potential release paths']
    },
    {
        category: 'Pressure Safety',
        title: 'Valve Isolation Procedures',
        content: 'Proper valve isolation is critical before maintenance. Double block and bleed procedures ensure no unexpected pressurization or product release.',
        keyPoints: ['Follow plant-specific isolation procedures', 'Verify zero energy state before work', 'Tag all isolation points clearly']
    },
    // Cryogenic Safety
    {
        category: 'Cryogenic Safety',
        title: 'Cold Box Entry Hazards',
        content: 'Cold boxes contain cryogenic equipment with extreme temperature differentials. Thermal shock can cause equipment failure and personnel injury.',
        keyPoints: ['Follow warm-up procedures before entry', 'Check for ice formation on external surfaces', 'Wear appropriate PPE for cold conditions']
    },
    {
        category: 'Cryogenic Safety',
        title: 'Thermal Contraction Effects',
        content: 'Cryogenic piping and equipment contracts significantly when cold. This can stress connections and create leak paths during thermal cycles.',
        keyPoints: ['Inspect flex joints and expansion loops regularly', 'Monitor for frost or ice indicating cold leaks', 'Report unusual sounds during startup/shutdown']
    },
    // Compressor Safety
    {
        category: 'Compressor Safety',
        title: 'Main Air Compressor (MAC) Awareness',
        content: 'The MAC is the heart of the ASU. Compressor failures can release high-energy rotating parts and cause catastrophic damage.',
        keyPoints: ['Never bypass compressor interlocks', 'Report unusual vibrations or sounds immediately', 'Maintain proper lubrication and cooling']
    },
    {
        category: 'Compressor Safety',
        title: 'Rotating Equipment Safety',
        content: 'Rotating equipment poses entanglement and struck-by hazards. Long hair, loose clothing, and jewelry can be caught in rotating parts.',
        keyPoints: ['Secure loose clothing and jewelry', 'Never reach around rotating equipment', 'Use proper lockout/tagout procedures']
    },
    // Column Safety
    {
        category: 'Column Safety',
        title: 'Distillation Column Operations',
        content: 'ASU columns operate at cryogenic temperatures and varying pressures. Sudden pressure or temperature changes can cause equipment damage.',
        keyPoints: ['Monitor column temperatures and pressures continuously', 'Follow startup/shutdown procedures exactly', 'Report any unusual column behavior immediately']
    },
    // Electrical Safety
    {
        category: 'Electrical Safety',
        title: 'High Voltage Awareness',
        content: 'ASU facilities contain high-voltage electrical equipment including motor starters and transformers. Arc flash incidents can cause severe burns and fatalities.',
        keyPoints: ['Maintain arc flash boundaries', 'Wear appropriate PPE for electrical work', 'Never work on energized equipment without proper training']
    },
    // Confined Space
    {
        category: 'Confined Space',
        title: 'Confined Space Entry Requirements',
        content: 'Many ASU areas are confined spaces including vessels, columns, and cold boxes. Entry requires permits, atmospheric monitoring, and rescue plans.',
        keyPoints: ['Never enter without a valid permit', 'Maintain continuous atmospheric monitoring', 'Have rescue equipment staged and attendant present']
    },
    // General Safety
    {
        category: 'General Safety',
        title: 'Stop Work Authority',
        content: 'Every employee has the authority and responsibility to stop work if they observe an unsafe condition or behavior.',
        keyPoints: ['Speak up if you see something unsafe', 'It\'s okay to ask questions', 'Safety is everyone\'s responsibility']
    },
    {
        category: 'General Safety',
        title: 'Housekeeping Excellence',
        content: 'Good housekeeping prevents slips, trips, falls, and fire hazards. A clean plant is a safe plant.',
        keyPoints: ['Clean up spills immediately', 'Keep walkways and exits clear', 'Dispose of oily rags in approved containers']
    },
    {
        category: 'General Safety',
        title: 'PPE - Your Last Line of Defense',
        content: 'Personal Protective Equipment is required for a reason. PPE has prevented countless injuries in industrial settings.',
        keyPoints: ['Inspect PPE before each use', 'Replace damaged or worn equipment', 'PPE must fit properly to be effective']
    },
    // Emergency Response
    {
        category: 'Emergency Response',
        title: 'Emergency Shutdown Procedures',
        content: 'Know your plant\'s emergency shutdown procedures. In an emergency, seconds count.',
        keyPoints: ['Know the location of ESD buttons', 'Understand alarm meanings and responses', 'Participate in emergency drills']
    },
    {
        category: 'Emergency Response',
        title: 'Fire Response in ASU Facilities',
        content: 'Fires in oxygen-enriched areas spread rapidly and burn intensely. Never attempt to fight an oxygen-fed fire without proper training.',
        keyPoints: ['Shut off oxygen source if safe to do so', 'Evacuate and call for help', 'Know your assembly point location']
    },
    // Process Safety
    {
        category: 'Process Safety',
        title: 'Management of Change (MOC)',
        content: 'All changes to equipment, procedures, or operating parameters must go through MOC review to identify potential hazards.',
        keyPoints: ['No change is too small for MOC consideration', 'Temporary changes need MOC too', 'Document all changes properly']
    },
    {
        category: 'Process Safety',
        title: 'Pre-Startup Safety Review',
        content: 'Before starting equipment after maintenance or modification, verify all safety systems are functional and procedures are ready.',
        keyPoints: ['Walk down equipment before startup', 'Verify all permits are closed', 'Confirm safety systems are enabled']
    },
    // Lockout/Tagout
    {
        category: 'Lockout/Tagout',
        title: 'LOTO Fundamentals',
        content: 'Lockout/Tagout protects workers from unexpected energization. Every energy source must be identified, isolated, and verified before work begins.',
        keyPoints: ['Identify ALL energy sources', 'Use personal locks and tags', 'Verify zero energy before starting work']
    },
    {
        category: 'Lockout/Tagout',
        title: 'Group Lockout Procedures',
        content: 'When multiple workers are involved, group lockout ensures everyone is protected. Each worker must apply their own lock.',
        keyPoints: ['Each worker applies personal lock', 'Last person on removes their lock first', 'Never remove another person\'s lock']
    },
    // Heat/Cold Stress
    {
        category: 'Environmental',
        title: 'Heat Stress Prevention',
        content: 'Working near hot equipment or in summer conditions increases heat stress risk. Know the signs: heavy sweating, weakness, cold/pale skin, nausea.',
        keyPoints: ['Stay hydrated - drink water every 20 minutes', 'Take breaks in cool areas', 'Watch for signs in yourself and coworkers']
    },
    {
        category: 'Environmental',
        title: 'Cold Exposure Safety',
        content: 'Cryogenic equipment and cold weather create hypothermia and frostbite risks. Exposed skin can freeze in seconds near cryogenic systems.',
        keyPoints: ['Layer clothing appropriately', 'Recognize early signs: shivering, confusion', 'Warm up gradually - not with direct heat']
    },
    // Line Breaking
    {
        category: 'Line Breaking',
        title: 'Line Breaking Safety',
        content: 'Breaking into process lines exposes workers to residual pressure, hazardous materials, and oxygen-deficient or enriched atmospheres.',
        keyPoints: ['Verify isolation and depressurization', 'Wear appropriate PPE including face shield', 'Crack connections slowly - never stand in front']
    },
    // Hot Work
    {
        category: 'Hot Work',
        title: 'Hot Work in ASU Facilities',
        content: 'Welding, cutting, and grinding in an ASU requires special precautions due to oxygen enrichment risks. Hot work permits are always required.',
        keyPoints: ['Verify no oxygen enrichment in work area', 'Fire watch during and 30 min after', 'Remove or shield combustibles within 35 feet']
    },
    // Lifting/Rigging
    {
        category: 'Lifting Safety',
        title: 'Rigging and Lifting Awareness',
        content: 'Improper rigging is a leading cause of serious injuries. Never work under suspended loads and always inspect rigging before use.',
        keyPoints: ['Never stand under suspended loads', 'Inspect slings, hooks, and hardware', 'Know load weight and rigging capacity']
    },
    {
        category: 'Lifting Safety',
        title: 'Back Safety and Ergonomics',
        content: 'Back injuries are among the most common workplace injuries. Use proper lifting techniques and mechanical aids when available.',
        keyPoints: ['Lift with your legs, not your back', 'Keep loads close to your body', 'Ask for help with heavy or awkward loads']
    },
    // Noise
    {
        category: 'Hearing Protection',
        title: 'Noise Exposure in ASU Operations',
        content: 'Compressors, blowers, and venting create noise levels that can cause permanent hearing damage. Hearing protection is mandatory in many areas.',
        keyPoints: ['Wear hearing protection in posted areas', 'Limit exposure time in high-noise areas', 'Get annual hearing tests']
    },
    // Chemical Handling
    {
        category: 'Chemical Safety',
        title: 'Chemical Handling and Storage',
        content: 'ASU facilities use various chemicals including lubricants, cleaners, and process chemicals. Know what you\'re working with before handling.',
        keyPoints: ['Read SDS before handling chemicals', 'Use proper PPE for each chemical', 'Never mix chemicals without authorization']
    },
    // Fall Protection
    {
        category: 'Fall Protection',
        title: 'Fall Prevention and Protection',
        content: 'Falls from height are a leading cause of fatalities. Use proper fall protection when working above 6 feet.',
        keyPoints: ['Inspect harness and lanyards before use', '100% tie-off when above 6 feet', 'Use guardrails when available']
    },
    {
        category: 'Fall Protection',
        title: 'Ladder Safety',
        content: 'Improper ladder use causes thousands of injuries annually. Choose the right ladder for the job and inspect before each use.',
        keyPoints: ['3-point contact when climbing', 'Don\'t overreach - move the ladder', 'Inspect for damage before use']
    },
    // Mobile Equipment
    {
        category: 'Mobile Equipment',
        title: 'Powered Industrial Vehicles',
        content: 'Forklifts, aerial lifts, and other mobile equipment require training and vigilance. Pedestrians and operators must stay alert.',
        keyPoints: ['Only trained/authorized operators', 'Pedestrians yield to equipment', 'Sound horn at blind corners']
    },
    // Fatigue
    {
        category: 'Human Factors',
        title: 'Fatigue Management',
        content: 'Fatigue impairs judgment and reaction time similar to alcohol intoxication. Manage your rest and recognize warning signs.',
        keyPoints: ['Get adequate sleep (7-9 hours)', 'Take breaks during long shifts', 'Speak up if too fatigued to work safely']
    },
    {
        category: 'Human Factors',
        title: 'Distraction and Complacency',
        content: 'Routine tasks can lead to complacency. Stay focused on the task at hand and avoid distractions, especially during critical operations.',
        keyPoints: ['Phones away during critical tasks', 'Use checklists for routine operations', 'Question anything that seems "off"']
    },
    // Oxygen Monitoring
    {
        category: 'Atmospheric Monitoring',
        title: 'Personal O2 Monitor Usage',
        content: 'Personal oxygen monitors are your lifeline in areas where oxygen displacement is possible. Know how to use and respond to alarms.',
        keyPoints: ['Wear monitor at breathing zone', 'Test/bump check before each use', 'Evacuate immediately if alarm sounds']
    },
    {
        category: 'Atmospheric Monitoring',
        title: 'Fixed Gas Detection Systems',
        content: 'ASU facilities have fixed gas detection for oxygen and other hazards. Know alarm levels and evacuation procedures.',
        keyPoints: ['Know your area\'s alarm points', 'Don\'t ignore or silence alarms', 'Report any detector malfunctions']
    },
    // Relief Valves
    {
        category: 'Pressure Relief',
        title: 'Relief Valve Awareness',
        content: 'Relief valves protect equipment and personnel from overpressure. Never block, plug, or modify relief devices without proper authorization.',
        keyPoints: ['Never block relief valve outlets', 'Stand clear of discharge paths', 'Report any relief valve activation']
    },
    // Vessel/Piping Integrity
    {
        category: 'Equipment Integrity',
        title: 'Vessel and Piping Inspection',
        content: 'Corrosion, erosion, and fatigue can weaken vessels and piping. Report any signs of degradation: rust, leaks, unusual vibration, or ice formation.',
        keyPoints: ['Report visible corrosion or damage', 'Monitor for unusual vibrations', 'Ice on warm lines may indicate leaks']
    },
    // Permit to Work
    {
        category: 'Permit Systems',
        title: 'Permit to Work System',
        content: 'The permit system ensures hazards are identified and controlled before work begins. Never start work without a valid permit.',
        keyPoints: ['Verify permit covers the scope of work', 'Follow all permit conditions', 'Close out permits when work is complete']
    },
    // Driving Safety
    {
        category: 'Driving Safety',
        title: 'Defensive Driving',
        content: 'Many ASU employees drive as part of their job. Defensive driving reduces accident risk. Arrive alive.',
        keyPoints: ['No phone use while driving', 'Adjust for weather conditions', 'Maintain safe following distance']
    },
    // First Aid
    {
        category: 'Emergency Response',
        title: 'First Aid Awareness',
        content: 'Knowing basic first aid can save a life. Know the location of first aid kits, AEDs, and emergency eyewash/showers.',
        keyPoints: ['Know first aid kit locations', 'Learn CPR and AED use', 'Know emergency numbers and procedures']
    },
    // Hazard Recognition
    {
        category: 'Hazard Recognition',
        title: 'Job Hazard Analysis',
        content: 'Before starting any task, take a moment to identify hazards. A quick mental JHA can prevent incidents.',
        keyPoints: ['What can go wrong?', 'What are the consequences?', 'What will I do to prevent it?']
    },
    {
        category: 'Hazard Recognition',
        title: 'Near Miss Reporting',
        content: 'Near misses are free lessons. Reporting them helps prevent future incidents. Every near miss is an opportunity to improve.',
        keyPoints: ['Report all near misses', 'No blame - focus on learning', 'Small fixes prevent big incidents']
    },
    // Electrical Safety - Arc Flash
    {
        category: 'Electrical Safety',
        title: 'Arc Flash Awareness',
        content: 'Arc flash events can release extreme heat, light, and pressure in milliseconds. Respect boundaries, labels, and energized work rules.',
        keyPoints: ['Follow arc flash labels and boundaries', 'Use required PPE for the task', 'De-energize whenever possible']
    },
    // Process Safety - Bypass Management
    {
        category: 'Process Safety',
        title: 'Temporary Bypass Discipline',
        content: 'Bypassing alarms, interlocks, or safeguards increases risk. Treat any bypass as temporary and controlled, with clear ownership and removal plan.',
        keyPoints: ['Use the formal approval process', 'Document who/what/why/when', 'Remove bypasses as soon as conditions allow']
    },
    // Cryogenic Safety - Cold Burns
    {
        category: 'Cryogenic Safety',
        title: 'Cryogenic Burns & Frostbite Prevention',
        content: 'Cryogenic liquids and frosted surfaces can cause instant tissue damage. Protect skin and eyes and avoid contact with cold metal surfaces.',
        keyPoints: ['Wear face shield and cryogenic gloves when needed', 'Treat frosted surfaces as cryogenic', 'Warm injuries slowly and seek medical help']
    },
    // Process Safety - Alarm Management
    {
        category: 'Process Safety',
        title: 'Alarm Management',
        content: 'Alarms are a safety layer. If alarms are ignored or routinely in alarm, critical warnings can be missed. Keep alarm responses disciplined.',
        keyPoints: ['Respond to alarms promptly and correctly', 'Report nuisance alarms for review', 'Don’t silence alarms without addressing the cause']
    },
    // Equipment Integrity - Pressure Traps
    {
        category: 'Equipment Integrity',
        title: 'Trapped Pressure & Ice Plugging',
        content: 'Blocked vents and trapped pockets can overpressure as equipment warms or as liquids expand. Ice plugs can hide developing hazards.',
        keyPoints: ['Verify vents/drains are clear before warm-up', 'Crack connections slowly and stand clear', 'Report unexpected frost/ice patterns']
    },
    // Human Factors - Communication
    {
        category: 'Human Factors',
        title: 'Three-Way Communication',
        content: 'Clear communication prevents errors during operations, maintenance, and abnormal events. Use three-way communication for critical tasks.',
        keyPoints: ['Sender: state message clearly', 'Receiver: repeat back', 'Sender: confirm correct understanding']
    }
];
// =============================================================================
// STATUS & PRIORITY
// =============================================================================
/**
 * Issue statuses (8 statuses for comprehensive tracking)
 * @constant {Array}
 */
const STATUSES = [
    'Open',
    'In Progress',
    'Pending Parts',
    'Pending Approval',
    'Pending Outage',
    'On Hold',
    'Complete',
    'Cancelled'
];
/**
 * Status colors (8 statuses)
 * @constant {Object}
 */
const STATUS_COLORS = {
    'Open': {
        background: '#D1FAE5',
        text: '#065F46',
        rowBackground: '#D1FAE5'
    },
    'In Progress': {
        background: '#FEF3C7',
        text: '#92400E',
        rowBackground: '#FEF3C7'
    },
    'Pending Parts': {
        background: '#E0E7FF',
        text: '#3730A3',
        rowBackground: '#E0E7FF'
    },
    'Pending Approval': {
        background: '#DBEAFE',
        text: '#1E40AF',
        rowBackground: '#DBEAFE'
    },
    'Pending Outage': {
        background: '#F3E8FF',
        text: '#6B21A8',
        rowBackground: '#F3E8FF'
    },
    'On Hold': {
        background: '#F5F5F4',
        text: '#57534E',
        rowBackground: '#F5F5F4'
    },
    'Complete': {
        background: '#DCFCE7',
        text: '#166534',
        rowBackground: '#DCFCE7'
    },
    'Cancelled': {
        background: '#FEE2E2',
        text: '#991B1B',
        rowBackground: '#FEE2E2'
    }
};
/**
 * Issue priorities (4 levels including Critical)
 * @constant {Array}
 */
const PRIORITIES = ['Critical', 'High', 'Medium', 'Low'];
/**
 * Priority colors (4 priorities)
 * @constant {Object}
 */
const PRIORITY_COLORS = {
    'Critical': {
        background: '#7F1D1D',
        text: '#FFFFFF'
    },
    'High': {
        background: '#FEE2E2',
        text: '#991B1B'
    },
    'Medium': {
        background: '#FEF3C7',
        text: '#92400E'
    },
    'Low': {
        background: '#D1FAE5',
        text: '#065F46'
    }
};
// =============================================================================
// IMPACT LEVELS
// =============================================================================
/**
 * Production impact levels
 * @constant {Array}
 */
const PRODUCTION_IMPACTS = ['None', 'Minor', 'Moderate', 'High', 'Critical'];
/**
 * Production impact levels with key mapping (used by alerts/reporting)
 * @constant {Object}
 */
const PRODUCTION_IMPACT_LEVELS = {
    CRITICAL: 'Critical',
    SIGNIFICANT: 'Significant',
    MODERATE: 'Moderate',
    MINOR: 'Minor',
    NONE: 'None'
};
/**
 * Environmental impact levels
 * @constant {Array}
 */
const ENVIRONMENTAL_IMPACTS = ['None', 'Minor', 'Moderate', 'Significant', 'Critical'];
/**
 * Quality impact levels
 * @constant {Array}
 */
const QUALITY_IMPACTS = ['None', 'Minor', 'Moderate', 'Significant', 'Critical'];
// =============================================================================
// SAFETY & RESPONSIBILITY
// =============================================================================
/**
 * Production risk levels used for prioritization and alerting
 * Order: Critical first for dropdown highlighting, forms may reverse for user-friendliness
 * @constant {Array}
 */
const PRODUCTION_RISK_LEVELS = ['Critical', 'High', 'Medium', 'Low'];
/**
 * Default responsible party options for assignment fields
 * @constant {Array}
 */
const RESPONSIBLE_PARTIES = [
    'Facility Manager',
    'Zone Engineer',
    'Lead Operator',
    'Maintenance Lead',
    'Instrumentation Tech',
    'Electrical Tech',
    'Mechanical Tech',
    'Process Engineer',
    'Safety Representative',
    'Contractor',
    'ROCC',
    'Other'
];
// =============================================================================
// MOC & RCA CONFIGURATION
// =============================================================================
/**
 * MOC types
 * @constant {Array}
 */
const MOC_TYPES = ['Temporary', 'Permanent', 'Emergency', 'Like-for-Like'];
/**
 * MOC required options
 * @constant {Array}
 */
const MOC_OPTIONS = ['No', 'Yes - Temporary', 'Yes - Permanent', 'Yes - Emergency', 'TBD'];
/**
 * RCA types
 * @constant {Array}
 */
const RCA_TYPES = ['5-Why', 'Fishbone', 'Fault Tree', 'FMEA', 'Formal Investigation'];
/**
 * Contributing factors for RCA
 * @constant {Array}
 */
const CONTRIBUTING_FACTORS = [
    'Human Error',
    'Equipment Failure',
    'Design Deficiency',
    'Procedure Issue',
    'Training Gap',
    'Communication',
    'Environmental',
    'Management System',
    'Maintenance',
    'External Factors'
];
// =============================================================================
// SOURCE TYPES (for ID Generation)
// =============================================================================
/**
 * Issue source types
 * @constant {Object}
 */
const SOURCE_TYPES = {
    'BW': { code: 'BW', name: 'Biweekly Meeting', description: 'Biweekly process engineering meeting' },
    'TA': { code: 'TA', name: 'TAR', description: 'Turnaround related' },
    'EM': { code: 'EM', name: 'Emergency', description: 'Emergency issue' },
    'AH': { code: 'AH', name: 'Ad Hoc', description: 'Ad hoc entry' },
    'AU': { code: 'AU', name: 'Audit', description: 'Audit finding' },
    'RO': { code: 'RO', name: 'ROCC', description: 'ROCC initiated' }
};
/**
 * Default source type
 * @constant {string}
 */
const DEFAULT_SOURCE = 'BW';
// =============================================================================
// MEETING & RESPONSIBILITY CONFIGURATION
// =============================================================================
/**
 * Meeting types for Phase 2 Meeting Tracking
 * @constant {Object}
 */
const MEETING_TYPES = {
    BW: { code: 'BW', name: 'Biweekly Meeting', description: 'Regular biweekly process engineering meeting' },
    EM: { code: 'EM', name: 'Emergency', description: 'Emergency response meeting' },
    TR: { code: 'TR', name: 'Training', description: 'Training session' },
    QR: { code: 'QR', name: 'Quality Review', description: 'Quality review meeting' }
};
/**
 * Validate if a meeting type is valid
 * @param {string} typeCode - Meeting type code (BW, EM, TR, QR)
 * @returns {boolean} True if valid
 */
function isValidMeetingType(typeCode) {
    return MEETING_TYPES.hasOwnProperty(typeCode);
}
/**
 * Attendee roles for meeting tracking
 * @constant {Array}
 */
const ATTENDEE_ROLES = [
    'Process Engineer',
    'Lead Operator',
    'Maintenance Supervisor',
    'Plant Manager',
    'Zone Engineer',
    'Controls Engineer',
    'Safety Representative',
    'Quality Engineer',
    'ROCC Representative',
    'AFF Engineer'
];
/**
 * Responsibility types for action assignment
 * @constant {Array}
 */
const RESPONSIBILITY_TYPES = [
    'ROCC',
    'SIO Process Engineer',
    'Zone Engineer',
    'AFF',
    'Controls',
    'Maintenance/Reliability',
    'Safety',
    'Operations',
    'Process Engineer',
    'Plant Manager',
    'Contractor',
    'Other'
];
/**
 * Department list for MOC and RCA tracking
 * @constant {Array}
 */
const DEPARTMENTS = [
    'Process Engineering',
    'Maintenance',
    'Operations',
    'Safety',
    'Quality',
    'Environmental',
    'Controls',
    'Reliability'
];
// =============================================================================
// EMAIL CONFIGURATION
// =============================================================================
/**
 * Email settings
 * @constant {Object}
 */
const EMAIL_CONFIG = {
    enabled: true,
    fromName: 'ASU Process Engineering Tracker',
    overdueWarningDays: 3,
    escalationDays: 7,
    dailyDigestHour: 6,
    weeklyReportDay: 1, // Monday
    maxRecipientsPerEmail: 50,
    // Distribution lists
    DISTRIBUTION_LIST: [],
    ESCALATION_LIST: [],
    DIVISION_LIST: [],
    CORPORATE_LIST: [],
    // Email templates
    TEMPLATES: {
        CRITICAL_ALERT: 'critical_alert',
        OVERDUE_ALERT: 'overdue_alert',
        DAILY_DIGEST: 'daily_digest',
        WEEKLY_SUMMARY: 'weekly_summary',
        MEETING_SUMMARY: 'meeting_summary'
    }
};
/**
 * Email template colors
 * @constant {Object}
 */
const EMAIL_COLORS = {
    primary: '#006272',
    primaryLight: '#E6F2F3',
    success: '#065F46',
    successLight: '#D1FAE5',
    warning: '#92400E',
    warningLight: '#FEF3C7',
    danger: '#991B1B',
    dangerLight: '#FEE2E2',
    text: '#1F2937',
    textLight: '#6B7280',
    border: '#E5E7EB',
    background: '#F9FAFB'
};
// =============================================================================
// USER ACCESS & DEPLOYMENT
// =============================================================================
/**
 * Current deployment phase flag (1 = foundation, 2 = enterprise, etc.)
 * @constant {number}
 */
const DEPLOYMENT_PHASE = 1;
/**
 * Admin user allow list (email addresses)
 * @constant {Array}
 */
const ADMIN_USERS = [
    'nfelix07@gmail.com',
    'nicholas.felix@airgas.com'
];
/**
 * Manager user allow list (email addresses)
 * Optional static allowlist; can also be configured via System Settings: managerEmails
 * @constant {Array}
 */
const MANAGER_USERS = [
    'nfelix07@gmail.com',
    'nicholas.felix@airgas.com'
];
/**
 * Editor user allow list (email addresses)
 * @constant {Array}
 */
const EDITOR_USERS = [];
// =============================================================================
// TRIGGER CONFIGURATION
// =============================================================================
/**
 * Trigger settings
 * @constant {Object}
 */
const TRIGGER_CONFIG = {
    dailyMaintenanceHour: 6,
    weeklyMaintenanceDay: ScriptApp.WeekDay.SUNDAY,
    weeklyMaintenanceHour: 6,
    syncDebounceMs: 500,
    maxRetries: 3
};
/**
 * Archive configuration
 * @constant {Object}
 */
const ARCHIVE_CONFIG = {
    ARCHIVE_DAYS: 90, // Days after closure before auto-archiving
    AUTO_ARCHIVE_ENABLED: true
};
/**
 * Archive days threshold (alias for convenience)
 * @constant {number}
 */
const ARCHIVE_DAYS = ARCHIVE_CONFIG.ARCHIVE_DAYS;
// =============================================================================
// UI CONFIGURATION
// =============================================================================
/**
 * Form dimensions
 * @constant {Object}
 */
const FORM_DIMENSIONS = {
    quickEntry: { width: 700, height: 600 },
    fullEntry: { width: 1000, height: 800 },
    filterPanel: { width: 350 },
    searchPanel: { width: 400 }
};
/**
 * Toast notification settings
 * @constant {Object}
 */
const TOAST_CONFIG = {
    defaultDuration: 3,
    successDuration: 3,
    errorDuration: 5,
    warningDuration: 4
};
// =============================================================================
// PERFORMANCE THRESHOLDS
// =============================================================================
/**
 * Performance benchmarks (in milliseconds)
 * @constant {Object}
 */
const PERFORMANCE_THRESHOLDS = {
    formLoad: 2000,
    issueSubmit: 2000,
    zoneSync: 3000,
    dashboardRefresh: 5000,
    search: 2000
};
// =============================================================================
// DASHBOARD CONFIGURATION
// =============================================================================
/**
 * Dashboard KPI thresholds
 * @constant {Object}
 */
const KPI_THRESHOLDS = {
    totalActive: { warning: 100, critical: 150 },
    openIssues: { warning: 30, critical: 50 },
    overdue: { warning: 5, critical: 10 },
    highPriority: { warning: 15, critical: 20 },
    avgDaysOpen: { warning: 14, critical: 21 },
    closedMTD: { warning: 15, critical: 10 } // Reversed - low is warning
};
// =============================================================================
// HELPER FUNCTIONS
// =============================================================================
/**
 * Get plant code from plant name
 * @param {string} plantName - Plant name
 * @returns {string|null} Plant code or null if not found
 */
function getPlantCode(plantName) {
    return PLANT_CODES[plantName] || null;
}
/**
 * Get plant configuration object from plant name or plant code
 * @param {string} plantNameOrCode
 * @return {Object|null}
 */
function getPlantConfig(plantNameOrCode) {
    if (!plantNameOrCode)
        return null;
    const raw = String(plantNameOrCode).trim();
    if (!raw)
        return null;
    // Allow lookup by code directly
    const upper = raw.toUpperCase();
    if (PLANTS && PLANTS[upper])
        return PLANTS[upper];
    // Lookup by plant name
    const code = getPlantCode(raw);
    if (!code)
        return null;
    return PLANTS[code] || null;
}
/**
 * Get plant name from plant code
 * @param {string} plantCode - Plant code
 * @returns {string|null} Plant name or null if not found
 */
function getPlantName(plantCode) {
    const plant = PLANTS[plantCode];
    return plant ? plant.name : null;
}
/**
 * Get zone from plant name
 * @param {string} plantName - Plant name
 * @returns {string|null} Zone name or null if not found
 */
function getZoneFromPlant(plantName) {
    const code = PLANT_CODES[plantName];
    if (!code)
        return null;
    const plant = PLANTS[code];
    return plant ? plant.zone : null;
}
/**
 * Backwards-compatible alias used by older modules.
 * @param {string} plantName
 * @return {string|null}
 */
function getZoneForPlant(plantName) {
    return getZoneFromPlant(plantName);
}
/**
 * Backwards-compatible alias used by older modules.
 * @return {Array}
 */
function getAllPlantNames() {
    return getActivePlantNames();
}
/**
 * Get plants in a zone
 * @param {string} zoneName - Zone name
 * @returns {Array} List of plant names
 */
function getPlantsInZone(zoneName) {
    return PLANTS_BY_ZONE[zoneName] || [];
}
/**
 * Get zone configuration
 * @param {string} zoneName - Zone name
 * @returns {Object|null} Zone config or null if not found
 */
function getZoneConfig(zoneName) {
    return ZONES[zoneName] || null;
}
/**
 * Get zone sheet name
 * @param {string} zoneName - Zone name
 * @returns {string|null} Sheet name or null if not found
 */
function getZoneSheetName(zoneName) {
    const zone = ZONES[zoneName];
    return zone ? zone.sheetName : null;
}
/**
 * Detect zone from current active sheet name
 * Shared utility used by Quick Entry, Full Entry, and Meeting forms
 * @return {Object} { zone: string|null, filterByZone: boolean }
 */
function detectZoneFromActiveSheet() {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const activeSheet = ss.getActiveSheet();
        const sheetName = activeSheet.getName();
        // Check if it's a zone tracker or zone dashboard sheet
        const zoneSheets = {
            'East Zone Tracker': 'East',
            'Central Zone Tracker': 'Central',
            'South Zone Tracker': 'South',
            'West Zone Tracker': 'West',
            'East Zone Dashboard': 'East',
            'Central Zone Dashboard': 'Central',
            'South Zone Dashboard': 'South',
            'West Zone Dashboard': 'West'
        };
        if (zoneSheets[sheetName]) {
            return { zone: zoneSheets[sheetName], filterByZone: true };
        }
        // Action Tracker, Meeting Log, or other sheets - show all plants
        return { zone: null, filterByZone: false };
    }
    catch (e) {
        Logger.log('Error detecting zone from sheet: ' + e.message);
        return { zone: null, filterByZone: false };
    }
}
/**
 * Get sub-categories for a category
 * @param {string} category - Category name
 * @returns {Array} List of sub-categories
 */
function getSubCategories(category) {
    return SUB_CATEGORIES[category] || [];
}
/**
 * Get status color configuration
 * @param {string} status - Status name
 * @returns {Object|null} Color config or null
 */
function getStatusColor(status) {
    return STATUS_COLORS[status] || null;
}
/**
 * Get priority color configuration
 * @param {string} priority - Priority name
 * @returns {Object|null} Color config or null
 */
function getPriorityColor(priority) {
    return PRIORITY_COLORS[priority] || null;
}
/**
 * Check if a value is a valid plant
 * @param {string} plantName - Plant name to check
 * @returns {boolean} True if valid
 */
function isValidPlant(plantName) {
    return ALL_PLANTS.includes(plantName);
}
/**
 * Check if a value is a valid zone
 * @param {string} zoneName - Zone name to check
 * @returns {boolean} True if valid
 */
function isValidZone(zoneName) {
    return ALL_ZONES.includes(zoneName);
}
/**
 * Check if a value is a valid status
 * @param {string} status - Status to check
 * @returns {boolean} True if valid
 */
function isValidStatus(status) {
    return STATUSES.includes(status);
}
/**
 * Check if a value is a valid priority
 * @param {string} priority - Priority to check
 * @returns {boolean} True if valid
 */
function isValidPriority(priority) {
    return PRIORITIES.includes(priority);
}
/**
 * Check if a value is a valid category
 * @param {string} category - Category to check
 * @returns {boolean} True if valid
 */
function isValidCategory(category) {
    return CATEGORIES.includes(category);
}
/**
 * Get a random safety moment for meeting display
 * @param {string} [category] - Optional category filter
 * @returns {Object} Safety moment object with title, content, keyPoints
 */
function getRandomSafetyMoment(category) {
    let moments = SAFETY_MOMENTS;
    // Filter by category if specified
    if (category) {
        moments = SAFETY_MOMENTS.filter(m => m.category === category);
        if (moments.length === 0)
            moments = SAFETY_MOMENTS; // Fallback to all
    }
    // Get random moment
    const randomIndex = Math.floor(Math.random() * moments.length);
    return moments[randomIndex];
}
/**
 * Get safety moment for a specific week (deterministic based on week number)
 * This ensures the same moment is shown for all meetings in the same week
 * @returns {Object} Safety moment object
 */
function getWeeklySafetyMoment() {
    const now = new Date();
    const startOfYear = new Date(now.getFullYear(), 0, 1);
    const weekNumber = Math.ceil((((now.getTime() - startOfYear.getTime()) / 86400000) + startOfYear.getDay() + 1) / 7);
    // Use week number to select moment (cycles through all moments)
    const momentIndex = weekNumber % SAFETY_MOMENTS.length;
    return SAFETY_MOMENTS[momentIndex];
}
/**
 * Get all safety moment categories
 * @returns {Array<string>} Array of unique category names
 */
function getSafetyMomentCategories() {
    const categories = [...new Set(SAFETY_MOMENTS.map(m => m.category))];
    return categories.sort();
}
/**
 * Get source type info
 * @param {string} sourceCode - Source code (e.g., 'BW')
 * @returns {Object|null} Source type info or null
 */
function getSourceType(sourceCode) {
    return SOURCE_TYPES[sourceCode] || null;
}
// =============================================================================
// SYSTEM SETTINGS HELPERS
// =============================================================================
/**
 * Get a system setting from the System Settings sheet
 * @param {string} key - Setting key
 * @returns {string|null} Setting value or null
 */
function getSystemSetting(key) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const settingsSheet = ss.getSheetByName(SHEET_NAMES.SYSTEM_SETTINGS);
        if (!settingsSheet)
            return null;
        const data = settingsSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === key) {
                return data[i][1];
            }
        }
        return null;
    }
    catch (e) {
        console.error('Error getting system setting:', e);
        return null;
    }
}
/**
 * Set a system setting in the System Settings sheet
 * @param {string} key - Setting key
 * @param {string} value - Setting value
 * @returns {boolean} True if successful
 */
function setSystemSetting(key, value) {
    try {
        // System Settings are privileged; restrict mutations to Manager/Admin.
        if (typeof requireManagerOrAdmin_ === 'function')
            requireManagerOrAdmin_();
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const settingsSheet = ss.getSheetByName(SHEET_NAMES.SYSTEM_SETTINGS);
        if (!settingsSheet)
            return false;
        const data = settingsSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === key) {
                settingsSheet.getRange(i + 1, 2).setValue(value);
                return true;
            }
        }
        // Key not found, add new row
        const lastRow = settingsSheet.getLastRow();
        settingsSheet.getRange(lastRow + 1, 1, 1, 2).setValues([[key, value]]);
        return true;
    }
    catch (e) {
        console.error('Error setting system setting:', e);
        return false;
    }
}
/**
 * Check if current user is an admin
 * @returns {boolean} True if admin
 */
function isCurrentUserAdmin() {
    try {
        const currentEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
        if (!currentEmail)
            return false;
        const adminEmails = getSystemSetting('adminEmails');
        // Prefer System Settings adminEmails, but also support static allowlist.
        const staticAdmins = [];
        try {
            if (typeof ADMIN_USERS !== 'undefined' && Array.isArray(ADMIN_USERS))
                staticAdmins.push(...ADMIN_USERS);
        }
        catch (e) { }
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG.ADMIN_USERS && Array.isArray(CONFIG.ADMIN_USERS))
                staticAdmins.push(...CONFIG.ADMIN_USERS);
        }
        catch (e) { }
        if (!adminEmails && staticAdmins.length === 0)
            return false;
        const adminList = []
            .concat(adminEmails ? adminEmails.split(',') : [])
            .concat(staticAdmins)
            .map(e => String(e || '').trim().toLowerCase())
            .filter(Boolean);
        return adminList.includes(currentEmail.toLowerCase());
    }
    catch (e) {
        console.error('Error checking admin status:', e);
        return false;
    }
}
/**
 * Check if current user is a manager
 * Uses System Settings key "managerEmails" (comma-separated list) and optional static allowlist.
 * @returns {boolean}
 */
function isCurrentUserManager() {
    try {
        const currentEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
        if (!currentEmail)
            return false;
        const managerEmails = getSystemSetting('managerEmails');
        const staticManagers = [];
        try {
            if (typeof MANAGER_USERS !== 'undefined' && Array.isArray(MANAGER_USERS))
                staticManagers.push(...MANAGER_USERS);
        }
        catch (e) { }
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG.MANAGER_USERS && Array.isArray(CONFIG.MANAGER_USERS))
                staticManagers.push(...CONFIG.MANAGER_USERS);
        }
        catch (e) { }
        if (!managerEmails && staticManagers.length === 0)
            return false;
        const managerList = []
            .concat(managerEmails ? managerEmails.split(',') : [])
            .concat(staticManagers)
            .map(e => String(e || '').trim().toLowerCase())
            .filter(Boolean);
        return managerList.includes(currentEmail.toLowerCase());
    }
    catch (e) {
        console.error('Error checking manager status:', e);
        return false;
    }
}
// =============================================================================
// VIEW MODE (ROLE OVERRIDE) - UI/TESTING ONLY
// =============================================================================
// This is a per-user UI override to let admins/managers "view as" Engineer/Operator
// to validate menu visibility and experience. It must NEVER grant elevated access.
const ASU_VIEW_MODE_PROP_KEY = 'ASU_VIEW_MODE'; // '', 'ENGINEER', 'OPERATOR'
function getAsuViewMode_() {
    try {
        const raw = PropertiesService.getUserProperties().getProperty(ASU_VIEW_MODE_PROP_KEY);
        const mode = String(raw || '').trim().toUpperCase();
        return (mode === 'ENGINEER' || mode === 'OPERATOR') ? mode : '';
    }
    catch (e) {
        return '';
    }
}
function setAsuViewMode_(mode) {
    try {
        const normalized = String(mode || '').trim().toUpperCase();
        const value = (normalized === 'ENGINEER' || normalized === 'OPERATOR') ? normalized : '';
        PropertiesService.getUserProperties().setProperty(ASU_VIEW_MODE_PROP_KEY, value);
    }
    catch (e) { }
}
function getAsuActualRole_() {
    try {
        if (isCurrentUserAdmin())
            return 'ADMIN';
        if (isCurrentUserManager())
            return 'MANAGER';
    }
    catch (e) { }
    return 'ENGINEER';
}
function getAsuEffectiveRole_() {
    const override = getAsuViewMode_();
    if (override === 'ENGINEER' || override === 'OPERATOR')
        return override;
    return getAsuActualRole_();
}
/**
 * Menu action: reset to actual role (no view override).
 */
function setAsuViewModeDefault() {
    setAsuViewMode_('');
    try {
        if (typeof createCustomMenu === 'function')
            createCustomMenu();
    }
    catch (e) { }
    try {
        SpreadsheetApp.getActiveSpreadsheet().toast('View Mode: Default (actual access)', 'ASU Tracker', 5);
    }
    catch (e) { }
}
/**
 * Menu action: view as Engineer (no Master/Admin menus; no privileged actions).
 */
function setAsuViewModeEngineer() {
    setAsuViewMode_('ENGINEER');
    try {
        if (typeof createCustomMenu === 'function')
            createCustomMenu();
    }
    catch (e) { }
    try {
        SpreadsheetApp.getActiveSpreadsheet().toast('View Mode: Engineer', 'ASU Tracker', 5);
    }
    catch (e) { }
}
/**
 * Menu action: view as Operator (minimal menus; no privileged actions).
 */
function setAsuViewModeOperator() {
    setAsuViewMode_('OPERATOR');
    try {
        if (typeof createCustomMenu === 'function')
            createCustomMenu();
    }
    catch (e) { }
    try {
        SpreadsheetApp.getActiveSpreadsheet().toast('View Mode: Operator', 'ASU Tracker', 5);
    }
    catch (e) { }
}
/**
 * Menu action: show current view mode + effective role.
 */
function showAsuViewMode() {
    const ui = SpreadsheetApp.getUi();
    try {
        const email = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim() || '(unknown user)';
        const actual = getAsuActualRole_();
        const override = getAsuViewMode_() || '(none)';
        const effective = getAsuEffectiveRole_();
        ui.alert('ASU View Mode', `User: ${email}\nActual role: ${actual}\nView override: ${override}\nEffective role: ${effective}`, ui.ButtonSet.OK);
    }
    catch (e) {
        ui.alert('ASU View Mode', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
// =============================================================================
// EMAIL TEST MODE (ROUTE ALL EMAILS)
// =============================================================================
function enableEmailOverrideToNfelix07() {
    const ui = SpreadsheetApp.getUi();
    try {
        if (typeof requireManagerOrAdmin_ === 'function')
            requireManagerOrAdmin_();
        const ok = setSystemSetting('emailOverrideTo', 'nfelix07@gmail.com');
        if (!ok)
            throw new Error('Failed to set system setting "emailOverrideTo"');
        try {
            if (typeof createCustomMenu === 'function')
                createCustomMenu();
        }
        catch (e) { }
        SpreadsheetApp.getActiveSpreadsheet().toast('Email Test Mode ON: all emails → nfelix07@gmail.com', 'ASU Tracker', 6);
    }
    catch (e) {
        ui.alert('Email Test Mode', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
function clearEmailOverride() {
    const ui = SpreadsheetApp.getUi();
    try {
        if (typeof requireManagerOrAdmin_ === 'function')
            requireManagerOrAdmin_();
        const ok = setSystemSetting('emailOverrideTo', '');
        if (!ok)
            throw new Error('Failed to clear system setting "emailOverrideTo"');
        try {
            if (typeof createCustomMenu === 'function')
                createCustomMenu();
        }
        catch (e) { }
        SpreadsheetApp.getActiveSpreadsheet().toast('Email Test Mode OFF: normal recipients restored', 'ASU Tracker', 6);
    }
    catch (e) {
        ui.alert('Email Test Mode', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
function showEmailOverride() {
    const ui = SpreadsheetApp.getUi();
    try {
        const v = (typeof getSystemSetting === 'function') ? getSystemSetting('emailOverrideTo') : '';
        const value = String(v || '').trim() || '(not set)';
        ui.alert('Email Override', `emailOverrideTo: ${value}`, ui.ButtonSet.OK);
    }
    catch (e) {
        ui.alert('Email Override', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
/**
 * Manager or Admin access check
 * @returns {boolean}
 */
function isCurrentUserManagerOrAdmin() {
    const role = getAsuEffectiveRole_();
    return role === 'ADMIN' || role === 'MANAGER';
}
/**
 * Guard for privileged operations (Master workbook setup/sequence sync).
 * Throws to ensure direct calls can't bypass menu visibility.
 */
function requireManagerOrAdmin_() {
    if (!isCurrentUserManagerOrAdmin()) {
        const email = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim() || '(unknown user)';
        const override = getAsuViewMode_();
        if (override) {
            throw new Error('Access denied (View Mode: ' + override + '). Clear View Mode (Settings → View Mode → Default). Current user: ' + email);
        }
        throw new Error('Access denied. Manager/Admin only. Current user: ' + email + '. Configure System Settings: adminEmails and/or managerEmails.');
    }
}
// =============================================================================
// LOGGING HELPERS
// =============================================================================
/**
 * Log an error to the Change Log sheet
 * Renamed to avoid conflict with Utilities.gs logError
 * @param {string} source - Error source (function name)
 * @param {Error} error - Error object
 */
function logErrorToSheet(source, error) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const logSheet = ss.getSheetByName(SHEET_NAMES.CHANGE_LOG);
        if (!logSheet)
            return;
        const timestamp = new Date();
        const user = Session.getActiveUser().getEmail();
        const message = `ERROR: ${error.message}`;
        logSheet.appendRow([timestamp, 'ERROR', source, '', message, user]);
    }
    catch (e) {
        console.error('Error logging error:', e);
    }
}
/**
 * Log a change to the Change Log sheet
 * @param {string} actionId - Related Action ID
 * @param {string} changeType - Type of change
 * @param {string} details - Change details
 */
function logChange(actionId, changeType, details) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const logSheet = ss.getSheetByName(SHEET_NAMES.CHANGE_LOG);
        if (!logSheet)
            return;
        const timestamp = new Date();
        const user = Session.getActiveUser().getEmail();
        logSheet.appendRow([timestamp, changeType, 'User Action', actionId, details, user]);
    }
    catch (e) {
        console.error('Error logging change:', e);
    }
}
// =============================================================================
// HELPER FUNCTIONS
// =============================================================================
/**
 * Get active plant names (all 20 plants)
 * @return {Array} Array of plant names
 */
function getActivePlantNames() {
    // ALL_PLANTS already contains plant names, not codes
    return ALL_PLANTS.slice();
}
/**
 * Get status options
 * @return {Array} Array of status values
 */
function getStatusOptions() {
    return STATUSES.slice(); // Return copy
}
/**
 * Get meeting type codes
 * @return {Array} Array of meeting type codes
 */
function getMeetingTypeCodes() {
    return ['BW', 'EM', 'TR', 'QR']; // Business Weekly, Emergency, Training, Quality Review
}
/**
 * Check if a feature is enabled
 * @param {string} feature - Feature name
 * @return {boolean} True if enabled
 */
function isFeatureEnabled(feature) {
    // Use CONFIG.FEATURE_FLAGS as the source of truth
    // This allows features to be enabled/disabled in the CONFIG object
    const featureFlags = {
        'QUICK_ENTRY': true,
        'FULL_ENTRY': true,
        'MEETING_TRACKING': true, // Enabled for Phase 2
        'MOC_TRACKING': true, // Enabled for Phase 2
        'RCA_TRACKING': true, // Enabled for Phase 2
        'WO_TRACKING': true, // Enabled for Phase 2
        'ROCC_INTEGRATION': true, // ROCC Bridge enabled
        'AUTOMATED_TRIGGERS': true,
        'MULTI_PLANT': true,
        'EMAIL_ALERTS': EMAIL_CONFIG.enabled,
        'CRITICAL_DETECTION': true,
        'WEEKLY_REPORTS': true,
        'ANALYTICS_DASHBOARD': DEPLOYMENT_PHASE >= 2
    };
    return featureFlags[feature] || false;
}
/**
 * Validate configuration
 * @return {Object} {valid: boolean, errors: Array}
 */
function validateConfig() {
    const errors = [];
    // Check required constants
    if (!PLANTS || Object.keys(PLANTS).length === 0) {
        errors.push('PLANTS configuration is missing or empty');
    }
    if (!SHEET_NAMES || !SHEET_NAMES.MAIN_TRACKER) {
        errors.push('SHEET_NAMES.MAIN_TRACKER is missing');
    }
    if (!STATUSES || STATUSES.length === 0) {
        errors.push('STATUSES configuration is missing or empty');
    }
    // Check plant count matches expected
    const expectedPlantCount = 20;
    const actualPlantCount = Object.keys(PLANTS).length;
    if (actualPlantCount !== expectedPlantCount) {
        errors.push(`Expected ${expectedPlantCount} plants, found ${actualPlantCount}`);
    }
    return {
        valid: errors.length === 0,
        errors: errors
    };
}
// =============================================================================
// EXPORTS (for module pattern if needed)
// =============================================================================
/**
 * Configuration namespace for external access
 * @namespace CONFIG
 */
const CONFIG = {
    SHEET_NAMES: SHEET_NAMES,
    SHEETS: SHEET_NAMES,
    ZONE_SHEETS: ZONE_SHEETS,
    PLANTS: PLANTS,
    PLANT_CODES: PLANT_CODES,
    PLANT_PREFIXES: PLANT_PREFIXES,
    PLANTS_BY_ZONE: PLANTS_BY_ZONE,
    ALL_PLANTS: ALL_PLANTS,
    ZONES: ZONES,
    ALL_ZONES: ALL_ZONES,
    CATEGORIES: CATEGORIES,
    SUB_CATEGORIES: SUB_CATEGORIES,
    SAFETY_MOMENTS: SAFETY_MOMENTS,
    STATUSES: STATUSES,
    STATUS_COLORS: STATUS_COLORS,
    PRIORITIES: PRIORITIES,
    PRIORITY_COLORS: PRIORITY_COLORS,
    PRODUCTION_IMPACTS: PRODUCTION_IMPACTS,
    PRODUCTION_IMPACT: PRODUCTION_IMPACT_LEVELS,
    ENVIRONMENTAL_IMPACTS: ENVIRONMENTAL_IMPACTS,
    QUALITY_IMPACTS: QUALITY_IMPACTS,
    PRODUCTION_RISK: PRODUCTION_RISK_LEVELS,
    MOC_TYPES: MOC_TYPES,
    MOC_OPTIONS: MOC_OPTIONS,
    RCA_TYPES: RCA_TYPES,
    CONTRIBUTING_FACTORS: CONTRIBUTING_FACTORS,
    SOURCE_TYPES: SOURCE_TYPES,
    DEFAULT_SOURCE: DEFAULT_SOURCE,
    RESPONSIBLE_PARTIES: RESPONSIBLE_PARTIES,
    // Phase 2 Meeting & Responsibility
    MEETING_TYPES: MEETING_TYPES,
    ATTENDEE_ROLES: ATTENDEE_ROLES,
    RESPONSIBILITY_TYPES: RESPONSIBILITY_TYPES,
    DEPARTMENTS: DEPARTMENTS,
    // Email configuration
    EMAIL: EMAIL_CONFIG,
    EMAIL_CONFIG: EMAIL_CONFIG,
    EMAIL_COLORS: EMAIL_COLORS,
    TRIGGERS: TRIGGER_CONFIG,
    FORMS: FORM_DIMENSIONS,
    TOAST: TOAST_CONFIG,
    PERFORMANCE: PERFORMANCE_THRESHOLDS,
    KPI: KPI_THRESHOLDS,
    DEPLOYMENT_PHASE: DEPLOYMENT_PHASE,
    ADMIN_USERS: ADMIN_USERS,
    MANAGER_USERS: MANAGER_USERS,
    EDITOR_USERS: EDITOR_USERS,
    ARCHIVE_DAYS: ARCHIVE_DAYS,
    ARCHIVE_CONFIG: ARCHIVE_CONFIG,
    // Nested deployment configuration
    DEPLOYMENT: {
        PHASE: DEPLOYMENT_PHASE,
        PILOT_PLANT: 'Bozrah'
    },
    // System information
    SYSTEM: {
        VERSION: '2.0.0',
        LAST_UPDATED: '2025-12-04',
        // Shared Sequence Configuration (for multi-workbook coordination)
        // Set this to the Spreadsheet ID of the master workbook that will store sequences
        // Leave empty/null to use local sequence storage (default)
        // To find Spreadsheet ID: Open workbook > File > Share > Copy link > Extract ID from URL
        SHARED_SEQUENCE_WORKBOOK_ID: null, // Example: '1tUw1ASSHwbTvJwbohBfC6Pk7utNv1oHmIZY8gF4aIk-QXRZ5-DBCX6Z_'
        DEBUG_MODE: false,
        TIMEZONE: 'America/New_York'
    },
    // Feature flags object for UI display
    FEATURE_FLAGS: {
        QUICK_ENTRY: true,
        FULL_ENTRY: true,
        MEETING_TRACKING: true, // Enabled for Phase 2 integration
        MOC_TRACKING: true, // Enabled for Phase 2 integration
        RCA_TRACKING: true, // Enabled for Phase 2 integration
        WO_TRACKING: true, // Enabled for Phase 2 integration
        ROCC_INTEGRATION: true, // ROCC Bridge for 24/7 operations handoff
        AUTOMATED_TRIGGERS: true,
        MULTI_PLANT: true,
        EMAIL_ALERTS: EMAIL_CONFIG.enabled,
        CRITICAL_DETECTION: true,
        WEEKLY_REPORTS: true,
        ANALYTICS_DASHBOARD: DEPLOYMENT_PHASE >= 2
    },
    // ROCC Operations Integration
    // Update SHEET_ID with your ROCC system spreadsheet ID
    ROCC: {
        SHEET_ID: '13Nhvb-Mhhw78c9NRJNMjvne2fahmXDhJvJCAFQdKGUY', // ROCC Operations Master spreadsheet (Work)
        MASTER_SHEET: 'ROCC_Master',
        REF_PLANTS_SHEET: 'REF_Plants',
        REF_CONFIG_SHEET: 'REF_Config',
        SLA_DEFAULTS: {
            Critical: 60, // 1 hour
            High: 240, // 4 hours
            Medium: 1440, // 24 hours (1 day)
            Low: 10080 // 7 days
        },
        SHIFTS: {
            DAY_START: 6, // 6:00 AM
            DAY_END: 18 // 6:00 PM
        }
    },
    // Zone contacts for escalation
    ZONE_CONTACTS: {
        East: [],
        Central: [],
        South: [],
        West: []
    }
};
