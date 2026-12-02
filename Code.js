/**
 * KICKOFF 5 — Google Apps Script backend.
 *
 * First-time setup:
 * 1. Bind this script to a Google Spreadsheet.
 * 2. Run setupKickoff5() and grant the requested permissions.
 * 3. Deploy as a web app (execute as you, access as appropriate).
 *
 * HTML scraping is inherently sensitive to upstream markup changes. Parsers
 * report source failures and retain the last good data where possible.
 */
var KICKOFF = {
  SHEETS: {
    Standings: ['league', 'rank', 'team', 'played', 'won', 'goalDifference', 'points', 'ucl', 'updatedAt'],
    Matches: ['id', 'dateGroup', 'date', 'league', 'kickoffKST', 'status', 'home', 'away', 'homeScore', 'awayScore', 'source', 'updatedAt'],
    News: ['url', 'title', 'source', 'credibility', 'publishedAt', 'league', 'updatedAt'],
    Subscribers: ['email', 'leagues', 'createdAt', 'active']
  },
  LEAGUES: [
    { key: 'EPL', name: '프리미어리그', espn: 'eng.1', url: 'https://www.espn.com/soccer/scoreboard/_/league/eng.1', table: 'https://www.espn.com/soccer/standings/_/league/eng.1' },
    { key: 'LaLiga', name: '라리가', espn: 'esp.1', url: 'https://www.espn.com/soccer/scoreboard/_/league/esp.1', table: 'https://www.espn.com/soccer/standings/_/league/esp.1' },
    { key: 'Bundesliga', name: '분데스리가', espn: 'ger.1', url: 'https://www.espn.com/soccer/scoreboard/_/league/ger.1', table: 'https://www.espn.com/soccer/standings/_/league/ger.1' },
    { key: 'SerieA', name: '세리에 A', espn: 'ita.1', url: 'https://www.espn.com/soccer/scoreboard/_/league/ita.1', table: 'https://www.espn.com/soccer/standings/_/league/ita.1' },
    { key: 'Ligue1', name: '리그 1', espn: 'fra.1', url: 'https://www.espn.com/soccer/scoreboard/_/league/fra.1', table: 'https://www.espn.com/soccer/standings/_/league/fra.1' }
  ],
  RSS: [
    { url: 'https://feeds.bbci.co.uk/sport/football/rss.xml', source: 'BBC Sport', credibility: 'Tier 1' },
    { url: 'https://www.theguardian.com/football/rss', source: 'The Guardian', credibility: 'Tier 1' },
    { url: 'https://www.theguardian.com/profile/fabrizio-romano/rss', source: 'Fabrizio Romano', credibility: 'Tier 1' }
  ],
  BBC_FIXTURES: 'https://www.bbc.com/sport/football/scores-fixtures',
  TIME_ZONE: 'Asia/Seoul'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('KICKOFF 5 | 유럽 축구')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Create the four database tabs and a daily 8AM KST newsletter trigger. */
function setupKickoff5() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Bind this Apps Script project to a Google Spreadsheet first.');
  PropertiesService.getScriptProperties().setProperty('KICKOFF_SPREADSHEET_ID', ss.getId());
  Object.keys(KICKOFF.SHEETS).forEach(function (name) {
    var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
    var headers = KICKOFF.SHEETS[name];
    if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  });
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (['sendDailyNewsletter', 'crawlNewsRSS', 'refreshAllData'].indexOf(trigger.getHandlerFunction()) !== -1) ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('sendDailyNewsletter').timeBased().everyDays(1).atHour(8).inTimezone(KICKOFF.TIME_ZONE).create();
  ScriptApp.newTrigger('crawlNewsRSS').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('refreshAllData').timeBased().everyHours(6).create();
  return {
    message: 'KICKOFF 5 database initialized; initial data sync started.',
    sync: refreshAllData()
  };
}

function getDb_() {
  var id = PropertiesService.getScriptProperties().getProperty('KICKOFF_SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Database not configured. Run setupKickoff5() from the bound spreadsheet.');
}

function getSheet_(name) {
  var sheet = getDb_().getSheetByName(name);
  if (!sheet) throw new Error('Missing sheet "' + name + '". Run setupKickoff5() first.');
  return sheet;
}

function rowsAsObjects_(sheet) {
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values.shift();
  return values.filter(function (row) { return row.some(function (cell) { return cell !== ''; }); })
    .map(function (row) {
      var item = {};
      headers.forEach(function (header, i) {
        if (row[i] instanceof Date) {
          if (header === 'date') item[header] = Utilities.formatDate(row[i], KICKOFF.TIME_ZONE, 'yyyy-MM-dd');
          else if (header === 'kickoffKST') item[header] = Utilities.formatDate(row[i], KICKOFF.TIME_ZONE, 'HH:mm');
          else if (header === 'home' || header === 'away') item[header] = '';
          else item[header] = row[i].toISOString();
        } else {
          item[header] = row[i];
        }
      });
      return item;
    });
}

function getInitialData() {
  var db = getDb_();
  return {
    standings: rowsAsObjects_(db.getSheetByName('Standings') || missingSheet_('Standings')),
    matches: dedupeMatches_(rowsAsObjects_(db.getSheetByName('Matches') || missingSheet_('Matches'))),
    news: rowsAsObjects_(db.getSheetByName('News') || missingSheet_('News')),
    lastSyncTime: PropertiesService.getScriptProperties().getProperty('KICKOFF_LAST_SYNC') || ''
  };
}

function missingSheet_(name) {
  throw new Error('Missing sheet "' + name + '". Run setupKickoff5() first.');
}

/** Fetch news immediately. This function only updates the News data set. */
function syncNewsNow() {
  var result = crawlNewsRSS();
  return {
    news: rowsAsObjects_(getSheet_('News')),
    lastSyncTime: PropertiesService.getScriptProperties().getProperty('KICKOFF_LAST_SYNC'),
    collected: result.collected,
    failures: result.failures
  };
}

/** Refresh match and table data from current static/SSR source pages. */
function refreshAllData() {
  return {
    schedules: crawlSchedules(),
    standings: crawlStandings(),
    news: crawlNewsRSS()
  };
}

function crawlSchedules() {
  var matches = [];
  var failures = [];
  // BBC's server-rendered fixture pages expose events; ESPN's scoreboard is
  // currently client-rendered and contains no event rows in its HTML response.
  var offsets = [-2, -1, 0, 1];
  var dates = offsets.map(function (offset) { return dateGroupFor_(offset); });
  var requests = dates.map(function (date) {
    return {
      url: KICKOFF.BBC_FIXTURES + '/' + date,
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; KICKOFF5/1.0)' }
    };
  });
  var responses;
  try {
    responses = UrlFetchApp.fetchAll(requests);
  } catch (error) {
    return { updated: 0, failures: ['BBC fixtures: ' + error.message] };
  }
  responses.forEach(function (response, index) {
    var code = response.getResponseCode();
    if (code < 200 || code >= 300) {
      failures.push('BBC fixtures ' + dates[index] + ': HTTP ' + code);
      return;
    }
    var parsed = parseBbcMatches_(response.getContentText(), dates[index]);
    matches = matches.concat(parsed);
    if (!parsed.length) failures.push('BBC fixtures ' + dates[index] + ': no Top 5 league events found');
  });
  matches = dedupeMatches_(matches);
  if (matches.length) upsertRows_('Matches', matches, 'id');
  PropertiesService.getScriptProperties().setProperty('KICKOFF_LAST_SYNC', new Date().toISOString());
  return { updated: matches.length, failures: failures };
}

function crawlStandings() {
  var updated = 0;
  var failures = [];
  KICKOFF.LEAGUES.forEach(function (league) {
    try {
      var parsed = parseEspnStandings_(fetchHtml_(league.table), league);
      if (!parsed.length) throw new Error('No recognizable table rows');
      replaceLeagueRows_('Standings', league.key, parsed);
      updated += parsed.length;
    } catch (error) {
      failures.push(league.key + ': ' + error.message);
    }
  });
  return { updated: updated, failures: failures };
}

function crawlNewsRSS() {
  var collected = [];
  var failures = [];
  var requests = KICKOFF.RSS.map(function (feed) {
    return {
      url: feed.url,
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; KICKOFF5/1.0)' }
    };
  });
  var responses;
  try {
    responses = UrlFetchApp.fetchAll(requests);
  } catch (error) {
    failures.push('RSS feeds: ' + error.message);
    PropertiesService.getScriptProperties().setProperty('KICKOFF_LAST_SYNC', new Date().toISOString());
    return { collected: 0, failures: failures };
  }
  responses.forEach(function (response, index) {
    var feed = KICKOFF.RSS[index];
    try {
      if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) {
        throw new Error('HTTP ' + response.getResponseCode());
      }
      var root = XmlService.parse(response.getContentText()).getRootElement();
      var channel = root.getChild('channel');
      if (!channel) throw new Error('RSS channel not found');
      channel.getChildren('item').forEach(function (item) {
        var title = childText_(item, 'title');
        var link = childText_(item, 'link');
        if (!title || !link) return;
        collected.push({
          url: link,
          title: title,
          source: feed.source,
          credibility: feed.credibility,
          publishedAt: parseDate_(childText_(item, 'pubDate')) || new Date(),
          league: inferLeague_(title),
          updatedAt: new Date()
        });
      });
    } catch (error) {
      failures.push(feed.source + ': ' + error.message);
    }
  });
  if (collected.length) upsertRows_('News', collected, 'url');
  PropertiesService.getScriptProperties().setProperty('KICKOFF_LAST_SYNC', new Date().toISOString());
  return { collected: collected.length, failures: failures };
}

function registerSubscriber(email, selectedLeagues) {
  var normalized = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalized)) throw new Error('올바른 이메일 주소를 입력해 주세요.');
  var allowed = KICKOFF.LEAGUES.map(function (league) { return league.key; });
  var leagues = Array.isArray(selectedLeagues) ? selectedLeagues.filter(function (key) {
    return allowed.indexOf(String(key)) !== -1;
  }) : [];
  if (!leagues.length) throw new Error('최소 한 개의 리그를 선택해 주세요.');
  var sheet = getSheet_('Subscribers');
  var existing = rowsAsObjects_(sheet);
  var found = false;
  existing.forEach(function (row) {
    if (String(row.email).toLowerCase() === normalized) {
      var rowIndex = existing.indexOf(row) + 2;
      sheet.getRange(rowIndex, 2, 1, 3).setValues([[leagues.join(','), row.createdAt || new Date(), true]]);
      found = true;
    }
  });
  if (!found) sheet.appendRow([normalized, leagues.join(','), new Date(), true]);
  var matches = dedupeMatches_(rowsAsObjects_(getSheet_('Matches')));
  var news = rowsAsObjects_(getSheet_('News'));
  sendNewsletterToSubscriber_(
    { email: normalized, leagues: leagues.join(',') },
    matches,
    news,
    relativeDateGroup_(-1),
    relativeDateGroup_(0)
  );
  return { success: true, message: '구독 신청이 완료되었고 첫 브리핑을 발송했습니다.' };
}

function authorizeMailApp() {
  MailApp.getRemainingDailyQuota();
}

/** Installed time trigger: runs once daily in Asia/Seoul. */
function sendDailyNewsletter() {
  var subscribers = rowsAsObjects_(getSheet_('Subscribers')).filter(function (row) {
    return row.active === true || String(row.active).toLowerCase() === 'true';
  });
  if (!subscribers.length) return 'No active subscribers.';
  var matches = dedupeMatches_(rowsAsObjects_(getSheet_('Matches')));
  var news = rowsAsObjects_(getSheet_('News'));
  var yesterday = relativeDateGroup_(-1);
  var today = relativeDateGroup_(0);
  subscribers.forEach(function (subscriber) {
    sendNewsletterToSubscriber_(subscriber, matches, news, yesterday, today);
  });
  return 'Sent newsletter to ' + subscribers.length + ' subscriber(s).';
}

function sendNewsletterToSubscriber_(subscriber, matches, news, yesterday, today) {
  var selected = String(subscriber.leagues || '').split(',');
  var leagueMatches = matches.filter(function (match) { return selected.indexOf(String(match.league)) !== -1; });
  var leagueNews = news.filter(function (article) {
    return !article.league || selected.indexOf(String(article.league)) !== -1;
  }).slice(0, 8);
  var results = leagueMatches.filter(function (match) { return match.dateGroup === yesterday; });
  var fixtures = leagueMatches.filter(function (match) { return match.dateGroup === today; });
  MailApp.sendEmail({
    to: subscriber.email,
    subject: 'KICKOFF 5 | 오늘의 유럽 축구 브리핑',
    name: 'KICKOFF 5',
    body: newsletterText_(results, fixtures, leagueNews),
    htmlBody: newsletterHtml_(results, fixtures, leagueNews)
  });
}

function newsletterText_(results, fixtures, news) {
  function matchLines_(items) {
    if (!items.length) return '등록된 경기가 없습니다.';
    return items.map(function (match) {
      var score = match.status === 'FT' ? (match.homeScore + ' - ' + match.awayScore) : (match.kickoffKST || '');
      return '- ' + match.league + ': ' + match.home + ' ' + score + ' ' + match.away;
    }).join('\n');
  }
  var articleLines = news.length ? news.map(function (item) {
    return '- ' + item.title + ' (' + item.url + ')';
  }).join('\n') : '새 뉴스가 없습니다.';
  return [
    'KICKOFF 5 | 오늘의 유럽 축구 브리핑',
    '',
    '어제 결과',
    matchLines_(results),
    '',
    '오늘 일정',
    matchLines_(fixtures),
    '',
    'Tier-1 뉴스',
    articleLines
  ].join('\n');
}

function newsletterHtml_(results, fixtures, news) {
  function matchRows_(items) {
    if (!items.length) return '<p style="color:#aaa">등록된 경기가 없습니다.</p>';
    return items.map(function (m) {
      var score = m.status === 'FT' ? (m.homeScore + ' - ' + m.awayScore) : (m.kickoffKST || '');
      return '<tr><td style="padding:9px;border-bottom:1px solid #333">' + escapeHtml_(m.league) + '</td>' +
        '<td style="padding:9px;border-bottom:1px solid #333">' + escapeHtml_(m.home) + ' <b>' + escapeHtml_(score) +
        '</b> ' + escapeHtml_(m.away) + '</td></tr>';
    }).join('');
  }
  var articles = news.length ? news.map(function (item) {
    return '<li style="margin:10px 0"><a style="color:#00d06c" href="' + escapeAttr_(item.url) + '">' +
      escapeHtml_(item.title) + '</a> <small style="color:#aaa">— ' + escapeHtml_(item.source) + '</small></li>';
  }).join('') : '<li>새 뉴스가 없습니다.</li>';
  return '<div style="font:14px Arial,sans-serif;background:#121212;color:#eee;padding:24px;max-width:680px;margin:auto">' +
    '<h1 style="color:#00d06c">KICKOFF 5</h1><p>유럽 축구 데일리 브리핑</p><h2>어제 결과</h2><table>' + matchRows_(results) +
    '</table><h2>오늘 일정</h2><table>' + matchRows_(fixtures) + '</table><h2>Tier-1 뉴스</h2><ul>' + articles +
    '</ul><p style="color:#888;font-size:12px">KICKOFF 5 뉴스레터</p></div>';
}

function parseEspnMatches_(html, league) {
  // ESPN's rendered scoreboard commonly includes compact event JSON in page HTML.
  var events = extractJsonObjects_(html, '"competitions"');
  var result = [];
  events.forEach(function (event) {
    try {
      var competition = event.competitions && event.competitions[0];
      if (!competition || !competition.competitors || competition.competitors.length < 2) return;
      var home = competition.competitors.filter(function (team) { return team.homeAway === 'home'; })[0];
      var away = competition.competitors.filter(function (team) { return team.homeAway === 'away'; })[0];
      if (!home || !away) return;
      var start = new Date(event.date || competition.date);
      if (isNaN(start.getTime())) return;
      var state = competition.status && competition.status.type;
      var finished = state && state.completed;
      var kst = Utilities.formatDate(start, KICKOFF.TIME_ZONE, 'HH:mm');
      result.push({
        id: String(event.id || [league.key, start.toISOString(), home.team.displayName, away.team.displayName].join('-')),
        dateGroup: groupForDate_(start),
        date: Utilities.formatDate(start, KICKOFF.TIME_ZONE, 'yyyy-MM-dd'),
        league: league.key,
        kickoffKST: finished ? 'FT' : kst,
        status: finished ? 'FT' : (state && state.name || 'UPCOMING'),
        home: home.team.displayName || home.team.name || '',
        away: away.team.displayName || away.team.name || '',
        homeScore: home.score || '',
        awayScore: away.score || '',
        source: 'ESPN',
        updatedAt: new Date()
      });
    } catch (ignore) { /* Skip malformed event only. */ }
  });
  return result;
}

function parseEspnStandings_(html, league) {
  var rows = String(html).match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi) || [];
  var teams = [];
  var statistics = [];
  var readingStatistics = false;
  rows.forEach(function (row) {
    var text = htmlToText_(row);
    if (/\bGP\s+W\s+D\s+L\s+F\s+A\s+GD\s+P\b/.test(text)) {
      readingStatistics = true;
      return;
    }
    if (/class="[^"]*\bteam-link\b/i.test(row)) {
      var rankMatch = row.match(/class="[^"]*team-position[^"]*"[^>]*>\s*(\d+)/i);
      var teamMatch = row.match(/class="[^"]*hide-mobile[^"]*"[^>]*>\s*<a\b[^>]*>([^<]+)<\/a>/i);
      if (rankMatch && teamMatch) {
        teams.push({ rank: Number(rankMatch[1]), team: decodeHtml_(teamMatch[1].trim()) });
      }
      return;
    }
    if (readingStatistics && /Table__TR--md/.test(row)) {
      var values = text.match(/[-+]?\d+/g);
      if (values && values.length >= 8) statistics.push(values.map(Number));
    }
  });
  return teams.reduce(function (output, team, index) {
    var stats = statistics[index];
    if (!stats || team.rank < 1 || team.rank > 30) return output;
    output.push({
      league: league.key,
      rank: team.rank,
      team: team.team,
      played: stats[0],
      won: stats[1],
      goalDifference: stats[6],
      points: stats[7],
      ucl: team.rank <= 4,
      updatedAt: new Date()
    });
    return output;
  }, []);
}

function parseBbcMatches_(html, sourceDate) {
  var leaguePaths = [
    { path: '/premier-league/table', key: 'EPL' },
    { path: '/spanish-la-liga/table', key: 'LaLiga' },
    { path: '/german-bundesliga/table', key: 'Bundesliga' },
    { path: '/italian-serie-a/table', key: 'SerieA' },
    { path: '/french-ligue-one/table', key: 'Ligue1' }
  ];
  var result = [];
  var startTimes = extractBbcStartTimes_(html);
  var events = /<li\b(?=[^>]*data-tipo-topic-id)[^>]*>[\s\S]*?<\/li>/gi;
  var item;
  while ((item = events.exec(String(html))) !== null) {
    var headingMarker = html.lastIndexOf('GroupHeader', item.index);
    if (headingMarker < 0) continue;
    var headingStart = html.lastIndexOf('<h2', headingMarker);
    var headingEnd = html.indexOf('</h2>', headingMarker);
    if (headingStart < 0 || headingEnd < 0) continue;
    var heading = html.substring(headingStart, headingEnd + 5);
    var href = heading.match(/href="([^"]+\/table)"/i);
    if (!href) continue;
    var league = leaguePaths.filter(function (candidate) {
      return href[1].indexOf(candidate.path) !== -1;
    })[0];
    if (!league) continue;

    var hiddenLabels = [];
    var labelRegex = /<span class="[^"]*visually-hidden[^"]*"[^>]*>([\s\S]*?)<\/span>/gi;
    var label;
    while ((label = labelRegex.exec(item[0])) !== null) hiddenLabels.push(decodeHtml_(label[1].trim()));
    if (hiddenLabels.length < 3) continue;
    var kickoffMatch = hiddenLabels[0].match(/\bkick off\s+(\d{1,2}:\d{2})/i);
    var teamNames = extractBbcTeamNames_(item[0]);
    var home = teamNames.length >= 4 ? teamNames[1] : hiddenLabels[1];
    var away = teamNames.length >= 4 ? teamNames[3] : hiddenLabels[hiddenLabels.length - 1];
    var homeScoreMatch = item[0].match(/class="[^"]*HomeScore[^"]*"[^>]*>\s*(-?\d+)\s*</i);
    var awayScoreMatch = item[0].match(/class="[^"]*AwayScore[^"]*"[^>]*>\s*(-?\d+)\s*</i);
    var fullTime = /\bFull time\b/i.test(hiddenLabels[0]) || /<div>\s*FT\s*<\/div>/i.test(item[0]);
    var eventId = item[0].match(/data-event-id="([^"]+)"/i);
    var eventDate = eventId && startTimes[eventId[1]] ? new Date(startTimes[eventId[1]]) : null;
    try {
      if (!eventDate || isNaN(eventDate.getTime())) {
        eventDate = Utilities.parseDate(
          sourceDate + ' ' + (kickoffMatch ? kickoffMatch[1] : '12:00'),
          'Europe/London',
          'yyyy-MM-dd HH:mm'
        );
      }
    } catch (error) {
      continue;
    }
    var status = fullTime ? 'FT' : (homeScoreMatch && awayScoreMatch ? 'LIVE' : 'UPCOMING');
    var topicId = item[0].match(/data-tipo-id="([^"]+)"/i);
    result.push({
      id: 'BBC-' + (topicId ? topicId[1] : [league.key, sourceDate, home, away].join('-')),
      dateGroup: groupForDate_(eventDate),
      date: Utilities.formatDate(eventDate, KICKOFF.TIME_ZONE, 'yyyy-MM-dd'),
      league: league.key,
      kickoffKST: status === 'FT' ? 'FT' : Utilities.formatDate(eventDate, KICKOFF.TIME_ZONE, 'HH:mm'),
      status: status,
      home: home,
      away: away,
      homeScore: homeScoreMatch ? Number(homeScoreMatch[1]) : '',
      awayScore: awayScoreMatch ? Number(awayScoreMatch[1]) : '',
      source: 'BBC Sport',
      updatedAt: new Date()
    });
  }
  return result;
}

function extractBbcStartTimes_(html) {
  var source = String(html).replace(/\\"/g, '"');
  var times = {};
  var eventRegex = /"id":"(s-[^"]+)"[\s\S]{0,1000}?"startDateTime":"([^"]+)"/g;
  var match;
  while ((match = eventRegex.exec(source)) !== null) {
    times[match[1]] = match[2];
  }
  return times;
}

function extractBbcTeamNames_(html) {
  var names = [];
  var teamRegex = /<span\b(?=[^>]*class="[^"]*(?:MobileValue|DesktopValue)[^"]*")[^>]*>([\s\S]*?)<\/span>/gi;
  var match;
  while ((match = teamRegex.exec(html)) !== null) {
    var name = decodeHtml_(match[1].replace(/<[^>]+>/g, '').trim());
    if (name) names.push(name);
  }
  return names;
}

function dedupeMatches_(matches) {
  var unique = {};
  matches.forEach(function (match) {
    var date = String(match.date || '').substring(0, 10);
    var home = String(match.home || '').trim();
    var away = String(match.away || '').trim();
    var matchKey = [
      String(match.league || '').toLowerCase(),
      normalizeTeam_(home),
      normalizeTeam_(away)
    ].join('|');
    if (!date || !home || !away || /^\?+$/.test(home) || /^\?+$/.test(away) || matchKey.indexOf('||') !== -1) return;
    match.dateGroup = groupForDate_(new Date(date + 'T12:00:00Z'));
    var candidates = unique[matchKey] || (unique[matchKey] = []);
    var dateValue = new Date(date + 'T00:00:00Z').getTime();
    var duplicate = candidates.filter(function (candidate) {
      var candidateDate = new Date(String(candidate.date).substring(0, 10) + 'T00:00:00Z').getTime();
      return Math.abs(dateValue - candidateDate) <= 24 * 60 * 60 * 1000;
    })[0];
    if (!duplicate) {
      candidates.push(match);
    } else if (matchQuality_(match) > matchQuality_(duplicate)) {
      candidates[candidates.indexOf(duplicate)] = match;
    }
  });
  return Object.keys(unique).reduce(function (result, key) {
    return result.concat(unique[key]);
  }, []);
}

function normalizeTeam_(team) {
  return String(team || '').toLowerCase().replace(/&amp;/g, '&').replace(/[^a-z0-9]/g, '');
}

function matchQuality_(match) {
  var hasScore = match.homeScore !== '' && match.awayScore !== '';
  var state = match.status === 'FT' ? 3 : match.status === 'LIVE' ? 2 : 1;
  var updated = new Date(match.updatedAt || 0).getTime() || 0;
  return (hasScore ? 1000000000000000 : 0) + state * 100000000000000 + updated;
}

function fetchHtml_(url) {
  var response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; KICKOFF5/1.0)' }
  });
  var code = response.getResponseCode();
  if (code < 200 || code >= 300) throw new Error('HTTP ' + code + ' fetching ' + url);
  return response.getContentText();
}

function extractJsonObjects_(html, marker) {
  var found = [];
  var pos = 0;
  while ((pos = html.indexOf(marker, pos)) !== -1) {
    var start = html.lastIndexOf('{', pos);
    var depth = 0, quoted = false, escaped = false, end = -1;
    for (var i = start; i < html.length; i++) {
      var ch = html.charAt(i);
      if (quoted) {
        if (escaped) escaped = false;
        else if (ch === '\\') escaped = true;
        else if (ch === '"') quoted = false;
      } else if (ch === '"') quoted = true;
      else if (ch === '{') depth++;
      else if (ch === '}' && --depth === 0) { end = i + 1; break; }
    }
    if (start >= 0 && end > start) {
      try {
        var parsed = JSON.parse(html.substring(start, end));
        if (parsed.competitions && parsed.competitions[0] && parsed.competitions[0].competitors) found.push(parsed);
      } catch (ignore) { /* The same marker can occur in non-JSON script text. */ }
      pos = end;
    } else pos += marker.length;
  }
  return found;
}

function htmlToText_(html) {
  return decodeHtml_(String(html)
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<\/?(?:td|th|tr|li|p|div|h[1-6])\b[^>]*>/gi, ' ')
    .replace(/<[^>]+>/g, ' '))
    .replace(/\s+/g, ' ').trim();
}

function decodeHtml_(value) {
  return String(value).replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&#(\d+);/g, function (_, code) { return String.fromCharCode(Number(code)); });
}

function childText_(element, name) {
  var child = element.getChild(name);
  return child ? child.getText().trim() : '';
}

function parseDate_(value) {
  if (!value) return '';
  var date = new Date(value);
  return isNaN(date.getTime()) ? '' : date;
}

function inferLeague_(title) {
  var text = String(title).toLowerCase();
  var patterns = [
    { key: 'EPL', words: ['premier league', 'arsenal', 'chelsea', 'liverpool', 'manchester city', 'manchester united', 'tottenham'] },
    { key: 'LaLiga', words: ['la liga', 'real madrid', 'barcelona', 'atletico madrid'] },
    { key: 'Bundesliga', words: ['bundesliga', 'bayern', 'borussia dortmund', 'leverkusen'] },
    { key: 'SerieA', words: ['serie a', 'inter milan', 'ac milan', 'juventus', 'napoli'] },
    { key: 'Ligue1', words: ['ligue 1', 'paris saint-germain', 'psg', 'monaco'] }
  ];
  for (var i = 0; i < patterns.length; i++) {
    if (patterns[i].words.some(function (word) { return text.indexOf(word) !== -1; })) return patterns[i].key;
  }
  return '';
}

function upsertRows_(sheetName, rows, key) {
  if (!rows.length) return;
  var sheet = getSheet_(sheetName);
  var headers = KICKOFF.SHEETS[sheetName];
  var existing = rowsAsObjects_(sheet);
  var byKey = {};
  existing.forEach(function (row, index) { byKey[String(row[key])] = index + 2; });
  rows.forEach(function (item) {
    var values = headers.map(function (header) { return item[header] === undefined ? '' : item[header]; });
    var rowIndex = byKey[String(item[key])];
    if (rowIndex) sheet.getRange(rowIndex, 1, 1, headers.length).setValues([values]);
    else {
      sheet.appendRow(values);
      byKey[String(item[key])] = sheet.getLastRow();
    }
  });
}

function replaceLeagueRows_(sheetName, leagueKey, rows) {
  var sheet = getSheet_(sheetName);
  var all = rowsAsObjects_(sheet).filter(function (item) { return String(item.league) !== leagueKey; }).concat(rows);
  var headers = KICKOFF.SHEETS[sheetName];
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (all.length) sheet.getRange(2, 1, all.length, headers.length).setValues(all.map(function (item) {
    return headers.map(function (header) { return item[header] === undefined ? '' : item[header]; });
  }));
}

function dateGroupFor_(offset) {
  var kstDate = Utilities.formatDate(new Date(), KICKOFF.TIME_ZONE, 'yyyy-MM-dd');
  var date = new Date(kstDate + 'T12:00:00Z');
  date.setUTCDate(date.getUTCDate() + offset);
  return Utilities.formatDate(date, KICKOFF.TIME_ZONE, 'yyyy-MM-dd');
}

function relativeDateGroup_(offset) {
  return offset === 0 ? 'today' : offset === -1 ? 'yesterday' : offset === 1 ? 'tomorrow' : dateGroupFor_(offset);
}

function groupForDate_(date) {
  var target = Utilities.formatDate(date, KICKOFF.TIME_ZONE, 'yyyy-MM-dd');
  var today = dateGroupFor_(0), yesterday = dateGroupFor_(-1), tomorrow = dateGroupFor_(1);
  return target === today ? 'today' : target === yesterday ? 'yesterday' : target === tomorrow ? 'tomorrow' : target;
}

function escapeHtml_(value) {
  return String(value == null ? '' : value).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function escapeAttr_(value) {
  return escapeHtml_(value).replace(/`/g, '&#96;');
}
