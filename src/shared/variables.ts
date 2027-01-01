
export type VariableType = 'SINGLE_LINE' | 'MULTI_LINE' | 'RTF' | 'DateTime' | 'Array' | 'Section' | 'MULTIPLE_CHOICE' | 'JSon';

/** A template variable, written in the document as a `{{variable_name}}` tag. */
export interface Variable {
    variable_id: number;
    variable_name: string;
    variable_desc: string;
    variable_type?: VariableType;
    default_value?: string | null;
    entity_type?: string | null;
    variable_format?: string | null;
    choices?: string[];
}

export type CreateVariableRequest = Omit<Variable, 'variable_id'>;

/** Marks one item of a Multiple Choice variable's list. */
export const CHOICE_KEY_ATTR = 'data-choice-key';


// Single source of truth for variable type options.
export const TYPE_OPTIONS = [
    { value: 'SINGLE_LINE' as VariableType, label: 'Single Line' },
    { value: 'MULTI_LINE' as VariableType, label: 'Multiple Line' },
    { value: 'RTF' as VariableType, label: 'RTF' },
    { value: 'DateTime' as VariableType, label: 'Date Time' },
    { value: 'Array' as VariableType, label: 'Array' },
    { value: 'Section' as VariableType, label: 'Section' },
    { value: 'MULTIPLE_CHOICE' as VariableType, label: 'Multiple Choice' },
    { value: 'JSon' as VariableType, label: 'JSON' },
] as const;

// An Array variable is named between percent signs, e.g. `%service_item%`.
export const ARRAY_NAME_HINT = 'An Array variable must be named between % signs, e.g. %service_item%';
export const isValidArrayName = (name: string): boolean => /^%[^%\s]+%$/.test(name.trim());

// A Section variable is named between hash signs, e.g. `#client_scope#`.
export const SECTION_NAME_HINT = 'A Section variable must be named between # signs, e.g. #client_scope#';
export const isValidSectionName = (name: string): boolean => /^#[^#\s]+#$/.test(name.trim());

/** The sign an Array (%) or Section (#) name is wrapped in; '' for every other type. */
export const nameWrapper = (type: string): string => (type == 'Array' ? '%' : type == 'Section' ? '#' : '');

export const NAME_CHARACTERS_HINT = 'Letters, numbers and underscores only; spaces become underscores';

/** What a name field keeps of the typed text: letters, digits and underscores, with spaces turned into underscores. */
export const sanitizeVariableName = (value: string): string =>
    value.replace(/\s+/g, '_').replace(/[^A-Za-z0-9_]/g, '');

/** A name without its wrapping signs, so the user only ever types the bare name. */
export const bareVariableName = (name: string, type: string): string => {
    const sign = nameWrapper(type);
    return sign ? name.replaceAll(sign, '').trim() : name.trim();
};

/** The name as it is stored: an Array or Section name gets its signs back, and spaces become underscores. */
export const wrapVariableName = (name: string, type: string): string => {
    const sign = nameWrapper(type);
    const bare = bareVariableName(name, type).replace(/\s+/g, '_');
    return sign && bare ? `${sign}${bare}${sign}` : name.trim();
};

/** Why a name does not fit the type; null when it is fine (or empty, which "required" already covers). */
export const variableNameError = (name: string, type: string): string | null => {
    if (name.trim() == '') return null;
    if (type == 'Array') return isValidArrayName(name) ? null : ARRAY_NAME_HINT;
    if (type == 'Section') return isValidSectionName(name) ? null : SECTION_NAME_HINT;

    return null;
};

const LABEL_BY_VALUE: Readonly<Record<VariableType, string>> = Object.fromEntries(
    TYPE_OPTIONS.map((o) => [o.value, o.label])
) as Readonly<Record<VariableType, string>>;

const TYPE_LABEL_MAP: Readonly<Record<string, VariableType>> = Object.fromEntries(
    TYPE_OPTIONS.map((o) => [o.label, o.value])
) as Readonly<Record<string, VariableType>>;

const VALID_VARIABLE_TYPES = TYPE_OPTIONS.map((o) => o.value) as readonly VariableType[];

const isVariableType = (v: string): v is VariableType =>
    (VALID_VARIABLE_TYPES as readonly string[]).includes(v);

export const normalizeToEnum = (val: string): VariableType | '' => {
    if (!val) return '';
    if (isVariableType(val)) return val;
    return TYPE_LABEL_MAP[val] ?? '';
};

export const getTypeLabel = (val?: string) => {
    if (!val) return '-';
    if (isVariableType(val)) return LABEL_BY_VALUE[val as VariableType] ?? '-';
    return val;
};
