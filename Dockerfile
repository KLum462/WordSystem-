# Stage 1: Build & Publish ASP.NET Core 8 API (+ Web Document Card)
FROM mcr.microsoft.com/dotnet/sdk:8.0 AS build
WORKDIR /src

# Copy project files first for better Docker layer caching
COPY ["WordServer.Api/WordServer.Api.csproj", "WordServer.Api/"]
COPY ["WordClient.Core/WordClient.Core.csproj", "WordClient.Core/"]
RUN dotnet restore "WordServer.Api/WordServer.Api.csproj"

# Copy remaining source files for WordClient.Core and WordServer.Api
COPY ["WordClient.Core/", "WordClient.Core/"]
COPY ["WordServer.Api/", "WordServer.Api/"]

RUN dotnet publish "WordServer.Api/WordServer.Api.csproj" \
    -c Release \
    -o /app/publish \
    --no-restore

# Stage 2: Minimal ASP.NET Core 8 Runtime
FROM mcr.microsoft.com/dotnet/aspnet:8.0 AS runtime
WORKDIR /app

ENV ASPNETCORE_URLS=http://+:8080 \
    ASPNETCORE_ENVIRONMENT=Production

EXPOSE 8080

COPY --from=build /app/publish .
RUN mkdir -p /app/App_Data/uploads /app/App_Data/templates /app/App_Data/documents /app/logs \
    && chown -R $APP_UID:$APP_UID /app/App_Data /app/logs

USER $APP_UID

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
    CMD bash -c 'exec 3<>/dev/tcp/127.0.0.1/8080 && printf "GET /api/health HTTP/1.1\r\nHost: localhost\r\nConnection: close\r\n\r\n" >&3 && head -n 1 <&3 | grep -q "200"' || exit 1

ENTRYPOINT ["dotnet", "WordServer.Api.dll"]
