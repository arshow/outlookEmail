(() => {
    const input = document.getElementById('pricingSearch');
    const empty = document.getElementById('pricingEmpty');
    const sections = [...document.querySelectorAll('[data-pricing-section]')].map(section => ({
        section,
        title: section.querySelector('summary').textContent.toLowerCase(),
        aliases: section.querySelector('.hint')?.textContent.toLowerCase() || '',
        tables: [...section.querySelectorAll('[data-pricing-table]')].map(table => ({
            table,
            title: table.querySelector('caption').textContent.toLowerCase(),
            rows: [...table.querySelectorAll('tbody tr')].map(row => ({
                row,
                text: row.textContent.toLowerCase(),
            })),
        })),
    }));

    input.addEventListener('input', () => {
        const words = input.value.toLowerCase().trim().split(/\s+/).filter(Boolean);
        let matches = 0;
        for (const group of sections) {
            let sectionMatches = 0;
            for (const entry of group.tables) {
                let tableMatches = 0;
                for (const item of entry.rows) {
                    const searchText = [group.title, group.aliases, entry.title, item.text].join(' ');
                    item.row.hidden = !words.every(word => searchText.includes(word));
                    if (!item.row.hidden) tableMatches += 1;
                }
                entry.table.hidden = tableMatches === 0;
                sectionMatches += tableMatches;
            }
            group.section.hidden = sectionMatches === 0;
            if (words.length) group.section.open = sectionMatches > 0;
            matches += sectionMatches;
        }
        empty.hidden = matches > 0;
    });
})();
