library(httr)
library(data.table)

res <- VERB("GET", url = "https://lm-api-reads.fantasy.espn.com/apis/v3/games/flb/seasons/2026/segments/0/leagues/49106/players?view=players_wl")

#cat(content(res, 'text'))

players = content(res, as = 'parsed')

PositionMappings <- read.csv("C:/Users/Zach/OneDrive/Documents/FantasySports/2026_Fantasy_Baseball_Model/Resources/PositionMapping/TemplatePositionMappings.csv")

for (i in 1:length(players)) {
  player <- PositionMappings[FALSE,]
  player[0:1, ] <- 0
  player$ESPNID = players[[i]][1]$player$id
  player$FullName = players[[i]][1]$player$fullName
  for (j in 0:22) {
    if (j %in% unlist(players[[i]][1]$player$eligibleSlots)) {
      player[1, j+3] = 1
    }
  }
  PositionMappings <- rbind(PositionMappings, player)
}

PositionMappings <- as.data.table(PositionMappings)
PositionMappings$LF <- NULL
PositionMappings$CF <- NULL
PositionMappings$RF <- NULL
PositionMappings$DH <- NULL
PositionMappings$P <- NULL
PositionMappings$BE <- NULL
PositionMappings$IL <- NULL
PositionMappings$X18 <- NULL
PositionMappings$IF <- NULL
PositionMappings$X20 <- NULL
PositionMappings$X21 <- NULL
PositionMappings$X22 <- NULL

write.csv(PositionMappings, "C:/Users/Zach/OneDrive/Documents/FantasySports/2026_Fantasy_Baseball_Model/Resources/PositionMapping/PositionMappings.csv", row.names =  FALSE)



