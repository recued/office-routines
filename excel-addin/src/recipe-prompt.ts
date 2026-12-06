const targets = {
    excel: { file: 'XLSX', live: 'Excel workbook' },
    word: { file: 'DOCX', live: 'Word document' },
    powerpoint: { file: 'PPTX', live: 'PowerPoint deck' },
};

export function recipePrompt(name: string, app: keyof typeof targets, savedFiles: boolean, parameters: Iterable<string>): string {
    const target = targets[app];
    const apply = `Apply my saved OfficeRoutines recipe \`${name}\``;
    const request = savedFiles
        ? `${apply} to [full paths to saved ${target.file} files]. Save verified copies in [full path to a new output folder].`
        : `${apply} to the open ${target.live} at [connected file path or alias].`;
    const values = [...parameters].map((parameter) => `Set recipe parameter \`${parameter}\` to [value for ${parameter}].`);
    return [request, ...values].join('\n');
}

export function bindCopyRecipePrompt(
    button: HTMLButtonElement,
    text: HTMLTextAreaElement,
    status: HTMLElement,
    getPrompt: () => string | undefined,
): () => void {
    let revision = 0;
    const reset = () => {
        revision++;
        text.hidden = true;
        text.value = '';
        status.textContent = '';
    };
    button.addEventListener('click', async () => {
        if (button.disabled) return;
        const prompt = getPrompt();
        if (!prompt) return;
        reset();
        const current = revision;
        try {
            await navigator.clipboard.writeText(prompt);
            if (current === revision) status.textContent = 'AI prompt copied.';
        } catch {
            if (current !== revision) return;
            text.value = prompt;
            text.hidden = false;
            text.focus();
            text.select();
            status.textContent = 'Copy the prompt from the text box.';
        }
    });
    return reset;
}
