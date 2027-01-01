import { useState } from 'react';

/** A dialog's working copy of a rule list, with one rule selected. */
export const useRuleDraft = <T extends { id: string }>(initial: () => T[]) => {
    const [draft, setDraft] = useState(() => {
        const rules = initial();

        return { rules, selectedId: rules.length ? rules[rules.length - 1].id : '' };
    });

    const { rules, selectedId } = draft;

    const setRules = (next: T[], selection: string = selectedId) =>
        setDraft({ rules: next, selectedId: selection });

    return {
        rules,
        selectedId,
        selected: rules.find((rule) => rule.id == selectedId) ?? null,
        select: (id: string) => setRules(rules, id),
        patchSelected: (patch: Partial<T>) =>
            setRules(rules.map((rule) => (rule.id == selectedId ? { ...rule, ...patch } : rule))),
        add: (rule: T) => setRules([...rules, rule], rule.id),
        remove: (id: string) => {
            const next = rules.filter((rule) => rule.id != id);

            setRules(next, next.length ? next[next.length - 1].id : '');
        },
        move: (index: number, delta: number) => {
            const target = index + delta;
            if (target < 0 || target >= rules.length) return;

            const next = [...rules];
            [next[index], next[target]] = [next[target], next[index]];
            setRules(next);
        },
    };
};
