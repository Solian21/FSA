export function pickLowestRandom(
  people,
  areaId,
  amountNeeded,
  deprioritizedIds = new Set()
) {
  const selected = [];

  while (selected.length < amountNeeded) {
    const remaining = people.filter(
      person => !selected.some(selectedPerson => selectedPerson.id === person.id)
    );

    if (remaining.length === 0) {
      break;
    }

    /* Avoid repeating the previous assignment whenever possible. Counts are
       the tie-breaker inside that preferred pool. */
    const notRecentlyAssigned = remaining.filter(
      person => !deprioritizedIds.has(person.id)
    );
    const preferredPeople = notRecentlyAssigned.length > 0
      ? notRecentlyAssigned
      : remaining;

    const lowestCount = Math.min(
      ...preferredPeople.map(person => person.counts?.[areaId] ?? 0)
    );

    const tiedPeople = preferredPeople.filter(
      person => (person.counts?.[areaId] ?? 0) === lowestCount
    );

    tiedPeople.sort(() => Math.random() - 0.5);

    for (const person of tiedPeople) {
      if (selected.length >= amountNeeded) {
        break;
      }

      selected.push(person);
    }
  }

  return selected;
}
