/**
 * Move emails with a specific label to the trash.
 *
 * @param {Date} beforeDate - Equivalent to the search operator "before:"
 * @param {Date} afterDate - Equivalent to the search operator "after:"
 * @param {string} targetLabelName - Label name to move to the trash
 * @param {string[]} excludeLabelNames - Label names to exclude from being moved to the trash
 * @param {boolean} excludeStarred - If true, starred emails are excluded from moving to the trash
 */
function moveLabeledThreadsToTrash_(
  beforeDate,
  afterDate,
  targetLabelName,
  excludeLabelNames = [],
  excludeStarred = true,
) {
  if (!(beforeDate instanceof Date)) {
    throw 'Type of "beforeDate" is invalid.';
  }
  if (!(afterDate instanceof Date)) {
    throw 'Type of "afterDate" is invalid.';
  }
  if (typeof targetLabelName !== "string") {
    throw 'Type of "targetLabelName" is invalid.';
  }
  if (
    !Array.isArray(excludeLabelNames) ||
    excludeLabelNames.some((labelName) => typeof labelName !== "string")
  ) {
    throw 'Type of "excludeLabelNames" is invalid.';
  }
  if (typeof excludeStarred !== "boolean") {
    throw 'Type of "excludeStarred" is invalid.';
  }
  const targetThread = getLabeledThreads_(
    beforeDate,
    afterDate,
    targetLabelName,
    excludeLabelNames,
    excludeStarred,
  );
  targetThread.forEach((thread) => thread.moveToTrash());
  return targetThread;
}

/**
 * Remove labels you want to exclude.
 *
 * @param {Date} beforeDate - Equivalent to the search operator "before:"
 * @param {Date} afterDate - Equivalent to the search operator "after:"
 * @param {string} dominantLabelName - Label name to keep
 * @param {string[]} recessiveLabelNames - Label names to remove
 * @param {string[]} excludeLabelNames - Label names to exclude from label removal
 * @param {boolean} excludeStarred - If true, starred emails are excluded from label removal
 */
function removeExclusiveLabelFromThreads_(
  beforeDate,
  afterDate,
  dominantLabelName,
  recessiveLabelNames = [],
  excludeLabelNames = [],
  excludeStarred = true,
) {
  if (!(beforeDate instanceof Date)) {
    throw 'Type of "beforeDate" is invalid.';
  }
  if (!(afterDate instanceof Date)) {
    throw 'Type of "afterDate" is invalid.';
  }
  if (typeof dominantLabelName !== "string") {
    throw 'Type of "dominantLabelName" is invalid.';
  }
  if (
    !Array.isArray(recessiveLabelNames) ||
    recessiveLabelNames.some((labelName) => typeof labelName !== "string")
  ) {
    throw 'Type of "recessiveLabelNames" is invalid.';
  }
  if (
    !Array.isArray(excludeLabelNames) ||
    excludeLabelNames.some((labelName) => typeof labelName !== "string")
  ) {
    throw 'Type of "excludeLabelNames" is invalid.';
  }
  if (typeof excludeStarred !== "boolean") {
    throw 'Type of "excludeStarred" is invalid.';
  }
  const targetThreads = getLabeledThreads_(
    beforeDate,
    afterDate,
    dominantLabelName,
    excludeLabelNames,
    excludeStarred,
  );
  targetThreads.forEach((thread) =>
    thread.getLabels().forEach((label) => {
      if (recessiveLabelNames.includes(label.getName())) {
        thread.removeLabel(label);
      }
    }),
  );
  return targetThreads;
}

/**
 * Get emails with a specific label.
 *
 * @param {Date} beforeDate - Equivalent to the search operator "before:"
 * @param {Date} afterDate - Equivalent to the search operator "after:"
 * @param {string} targetLabelName - Label name to get
 * @param {string[]} excludeLabelNames - Label names to exclude from email retrieval
 * @param {boolean} excludeStarred - If true, starred emails are excluded from email retrieval
 */
function getLabeledThreads_(
  beforeDate,
  afterDate,
  targetLabelName,
  excludeLabelNames,
  excludeStarred,
) {
  if (!(beforeDate instanceof Date)) {
    throw 'Type of "beforeDate" is invalid.';
  }
  if (!(afterDate instanceof Date)) {
    throw 'Type of "afterDate" is invalid.';
  }
  if (typeof targetLabelName !== "string") {
    throw 'Type of "targetLabelName" is invalid.';
  }
  if (
    !Array.isArray(excludeLabelNames) ||
    excludeLabelNames.some((labelName) => typeof labelName !== "string")
  ) {
    throw 'Type of "excludeLabelNames" is invalid.';
  }
  if (typeof excludeStarred !== "boolean") {
    throw 'Type of "excludeStarred" is invalid.';
  }
  [targetLabelName].concat(excludeLabelNames).forEach((labelName) => {
    if (GmailApp.getUserLabelByName(labelName) === null) {
      throw `Label "${labelName}" does not exists.`;
    }
  });
  const formatDate = (date) =>
    `${date.getFullYear()}-${(date.getMonth() + 1)
      .toString()
      .padStart(2, "0")}-${date.getDate().toString().padStart(2, "0")}`;
  const searchString = [
    `label: ${targetLabelName}`,
    `before: ${formatDate(beforeDate)}`,
    `after: ${formatDate(afterDate)}`,
  ].join(" ");

  const foundThreads = GmailApp.search(searchString);
  if (excludeLabelNames.length === 0 && !excludeStarred) {
    return foundThreads;
  }

  const filteredByLabelThreads =
    excludeLabelNames.length === 0
      ? foundThreads
      : foundThreads.filter((thread) =>
          thread
            .getLabels()
            .map((label) => label.getName())
            .every((labelName) => !excludeLabelNames.includes(labelName)),
        );
  if (!excludeStarred) {
    return filteredByLabelThreads;
  }

  const starredExcludedThreads = filteredByLabelThreads.filter(
    (thread) => !thread.hasStarredMessages(),
  );
  return starredExcludedThreads;
}
