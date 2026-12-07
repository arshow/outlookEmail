(() => {
    const input = document.getElementById('pricingSearch');
    const empty = document.getElementById('pricingEmpty');
    const overview = document.getElementById('pricingOverview');
    const overviewRows = [...document.querySelectorAll('[data-pricing-overview-row]')];
    function searchText(element) {
        const labels = [...element.querySelectorAll('[data-original-label]')].map(el => el.dataset.originalLabel);
        return [element.textContent, element.dataset.originalLabel, ...labels].join(' ').toLowerCase();
    }
    const sections = [...document.querySelectorAll('[data-pricing-section]')].map(section => ({
        section,
        title: section.querySelector('summary').textContent.toLowerCase(),
        aliases: section.querySelector('.hint')?.textContent.toLowerCase() || '',
        tables: [...section.querySelectorAll('[data-pricing-table]')].map(table => ({
            table,
            title: searchText(table.querySelector('caption')),
            rows: [...table.querySelectorAll('tbody tr')].map(row => ({
                row,
                text: searchText(row),
            })),
        })),
    }));

    function filter() {
        const words = input.value.toLowerCase().trim().split(/\s+/).filter(Boolean);
        let overviewMatches = 0;
        for (const row of overviewRows) {
            const text = row.textContent.toLowerCase();
            row.hidden = !words.every(word => text.includes(word));
            if (!row.hidden) overviewMatches += 1;
        }
        if (overview) overview.hidden = overviewMatches === 0;
        let detailMatches = 0;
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
            if (words.length) group.section.open = overviewMatches === 0 && sectionMatches > 0;
            detailMatches += sectionMatches;
        }
        empty.hidden = overviewMatches + detailMatches > 0;
    }

    input.addEventListener('input', filter);
    for (const link of document.querySelectorAll('[data-pricing-detail]')) {
        link.addEventListener('click', () => {
            input.value = '';
            filter();
            document.getElementById(link.hash.slice(1)).open = true;
        });
    }
    const initialSection = document.getElementById(location.hash.slice(1));
    if (initialSection?.matches('[data-pricing-section]')) initialSection.open = true;
})();
