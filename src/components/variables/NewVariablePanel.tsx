// "Map with variable": the card above the variable list, to add a variable in place.
import { useState } from 'react';
import { ActionIcon, Group, Select, Text, TextInput, Textarea, Tooltip } from '@mantine/core';
import { IconBaselineDensityMedium, IconBrackets,
    IconChecklist, IconCalendarTime, IconCheck, IconLayoutList, IconMinus, IconTypography } from '@tabler/icons-react';

import type { Variable, VariableType } from '../../features/variables/variables';
import {
    NAME_CHARACTERS_HINT,
    TYPE_OPTIONS,
    bareVariableName,
    nameWrapper,
    sanitizeVariableName,
    wrapVariableName,
} from '../../features/variables/variables';

import type { VariablesSource } from './VariablesPanel';

interface NewVariablePanelProps {
    /** The variable just created, so the dialog can pick it. */
    onCreated(variable: Variable): void;
    onClose(): void;
    /** The host's variable list, which saves the new variable. */
    source?: Pick<VariablesSource, 'onCreateVariable' | 'entityTypes' | 'newVariableEntityType'>;
}

const TYPE_ICONS: Record<VariableType, React.ReactNode> = {
    SINGLE_LINE: <IconMinus size={16} />,
    MULTI_LINE: <IconBaselineDensityMedium size={16} />,
    RTF: <IconTypography size={16} />,
    DateTime: <IconCalendarTime size={16} />,
    Array: <IconBrackets size={16} />,
    Section: <IconLayoutList size={16} />,
    MULTIPLE_CHOICE: <IconChecklist size={16} />,
    JSon: <IconBrackets size={16} />,
};

export const NewVariablePanel = ({ onCreated, onClose, source }: NewVariablePanelProps) => {
    const [isSaving, setIsSaving] = useState(false);
    const [failure, setFailure] = useState<string | null>(null);
    const [name, setName] = useState('');
    const [description, setDescription] = useState('');
    const [type, setType] = useState<VariableType>('SINGLE_LINE');
    const [defaultValue, setDefaultValue] = useState('');
    // Starts as the template's entity type; the author can change or clear it for this variable.
    // undefined = untouched, so the value follows the template's entity type if it changes.
    const [entityOverride, setEntityType] = useState<string | null | undefined>(undefined);
    const entityType = entityOverride !== undefined ? entityOverride : (source?.newVariableEntityType ?? null);

    // The field being typed in: its tooltip stays hidden, the label only helps before and after.
    const [focused, setFocused] = useState<string | null>(null);
    const field = (label: string) => ({
        onFocus: () => setFocused(label),
        onBlur: () => setFocused(null),
    });

    // An Array or Section name is typed bare: its % or # signs are added when the variable is created.
    const sign = nameWrapper(type);
    const bareName = bareVariableName(name, type);
    const canCreate = bareName != '' && !isSaving;

    // A single line holds no line breaks, even if the text was typed while another type was chosen.
    // An Array or Section variable has no default value; whatever was typed before switching to it is left out.
    const noDefault = type == 'Array' || type == 'Section' || type == 'JSon';
    const defaultText = noDefault
        ? ''
        : type == 'SINGLE_LINE'
          ? defaultValue.replace(/\s*[\r\n]+\s*/g, ' ')
          : defaultValue;

    const create = async () => {
        if (!canCreate || !source?.onCreateVariable) return;

        setIsSaving(true);
        setFailure(null);

        try {
            const created = await source.onCreateVariable({
                variable_name: wrapVariableName(name, type),
                variable_desc: description,
                variable_type: type,
                default_value: defaultText || undefined,
                entity_type: entityType || undefined,
            });

            onCreated(created);
            onClose();
        } catch (error) {
            setFailure(error instanceof Error ? error.message : 'The variable could not be created.');
        } finally {
            setIsSaving(false);
        }
    };

    const onKeyDown = (event: React.KeyboardEvent) => {
        if (event.key != 'Enter' || (event.target as HTMLElement).closest('button')) return;

        // In a text area Enter is a new line; Ctrl or Cmd with it creates.
        if ((event.target as HTMLElement).tagName == 'TEXTAREA' && !event.ctrlKey && !event.metaKey) return;

        event.preventDefault();
        void create();
    };

    return (
        <div className="kvmb-ae-newvar" onKeyDown={onKeyDown}>
            <Group gap={6} mb={8} wrap="nowrap">
                <Tooltip label="Variable name" disabled={focused == 'Variable name'} withArrow openDelay={300} withinPortal>
                    <TextInput
                        size="xs"
                        style={{ flex: 1 }}
                        placeholder={
                            type == 'Array'
                                ? 'Variable name, e.g. service_item'
                                : type == 'Section'
                                  ? 'Variable name, e.g. client_scope'
                                  : 'Variable name, e.g. company_name'
                        }
                        aria-label="Variable name"
                        inputWrapperOrder={['label', 'input', 'description', 'error']}
                        description={sign && bareName ? `Saved as ${wrapVariableName(name, type)}` : NAME_CHARACTERS_HINT}
                        {...field('Variable name')}
                        value={name}
                        onChange={(event) => setName(sanitizeVariableName(event.currentTarget.value))}
                        autoFocus
                    />
                </Tooltip>

                {/* Choices are entered in the variables master, so this quick panel does not offer Multiple Choice. */}
                {TYPE_OPTIONS.filter((option) => option.value != 'MULTIPLE_CHOICE').map((option) => (
                    <Tooltip key={option.value} label={option.label} withArrow openDelay={300} withinPortal>
                        <ActionIcon
                            size={30}
                            variant={type == option.value ? 'filled' : 'default'}
                            color={type == option.value ? 'gray' : undefined}
                            aria-label={option.label}
                            aria-pressed={type == option.value}
                            onClick={() => setType(option.value)}
                        >
                            {TYPE_ICONS[option.value]}
                        </ActionIcon>
                    </Tooltip>
                ))}
            </Group>

            <Tooltip label="Description" disabled={focused == 'Description'} withArrow openDelay={300} withinPortal>
                <TextInput
                    size="xs"
                    mb={8}
                    placeholder="Description, e.g. to hold company name"
                    aria-label="Variable description"
                    {...field('Description')}
                    value={description}
                    onChange={(event) => setDescription(event.currentTarget.value)}
                />
            </Tooltip>

            {source?.entityTypes && source.entityTypes.length > 0 && (
                <Select
                    size="xs"
                    mb={8}
                    placeholder="Entity type"
                    aria-label="Entity type"
                    searchable
                    clearable
                    data={[...source.entityTypes]}
                    value={entityType}
                    onChange={setEntityType}
                    onKeyDown={(event) => event.stopPropagation()}
                />
            )}

            {failure && (
                <Text size="xs" c="red" mb={8} role="alert">
                    {failure}
                </Text>
            )}

            <Group gap={6} wrap="nowrap" align="flex-end">
                <Tooltip
                    label="Default value"
                    disabled={focused == 'Default value'}
                    withArrow
                    openDelay={300}
                    withinPortal
                >
                    <div style={{ flex: 1 }}>
                    {noDefault ? (
                        <TextInput
                            size="xs"
                            style={{ flex: 1 }}
                            placeholder="Default value (optional)"
                            aria-label="Default value"
                            value=""
                            disabled
                        />
                    ) : type == 'SINGLE_LINE' ? (
                        <TextInput
                            size="xs"
                            style={{ flex: 1 }}
                            placeholder="Default value (optional)"
                            aria-label="Default value"
                            {...field('Default value')}
                            value={defaultValue}
                            onChange={(event) => setDefaultValue(event.currentTarget.value)}
                        />
                    ) : (
                        <Textarea
                            size="xs"
                            style={{ flex: 1 }}
                            placeholder="Default value (optional)"
                            aria-label="Default value"
                            {...field('Default value')}
                            value={defaultValue}
                            onChange={(event) => setDefaultValue(event.currentTarget.value)}
                            autosize
                            minRows={2}
                            maxRows={6}
                        />
                    )}
                    </div>
                </Tooltip>

                <Tooltip label="Create variable" withArrow openDelay={300} withinPortal>
                    <ActionIcon
                        size={30}
                        color="green"
                        aria-label="Create variable"
                        onClick={create}
                        loading={isSaving}
                        disabled={!canCreate}
                    >
                        <IconCheck size={16} />
                    </ActionIcon>
                </Tooltip>
            </Group>
        </div>
    );
};
