using System.Net;
using RipDisc.Core;
using Xunit;

namespace RipDisc.Tests;

public class TitleLookupTests
{
    private const string Valley = "{\"d\":[" +
        "{\"id\":\"tt0033729\",\"l\":\"How Green Was My Valley\",\"q\":\"feature\",\"qid\":\"movie\",\"y\":1941,\"s\":\"Walter Pidgeon, Maureen O'Hara\"}," +
        "{\"id\":\"tt0075520\",\"l\":\"How Green Was My Valley\",\"qid\":\"tvMiniSeries\",\"y\":1975,\"s\":\"Stanley Baker\"}," +
        "{\"id\":\"tt9999999\",\"l\":\"Some Song\",\"qid\":\"musicVideo\",\"y\":2001}," +
        "{\"id\":\"nm0000001\",\"l\":\"A Person\"}]}";

    private sealed class FakeHandler : HttpMessageHandler
    {
        public List<string> Urls { get; } = new();
        public Func<string, string> Answer { get; init; } = _ => "{\"d\":[]}";
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Urls.Add(request.RequestUri!.AbsoluteUri);
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(Answer(request.RequestUri!.AbsoluteUri)) });
        }
    }

    [Fact]
    public void Parse_KeepsTitles_DropsMusicVideosAndPeople()
    {
        var hits = TitleLookup.Parse(Valley);
        Assert.Equal(2, hits.Count);
        Assert.Equal("How Green Was My Valley (1941)", hits[0].FolderTitle);
        Assert.Equal("Movie", hits[0].Kind);
        Assert.False(hits[0].IsTv);
        Assert.True(hits[1].IsTv);
        Assert.Contains("Walter Pidgeon", hits[0].ToString());
    }

    [Theory]
    [InlineData("how green valley", "how green")]
    [InlineData("michael collins b 16x9lb pal 1", "michael collins")]
    [InlineData("two words", null)]
    public void ShorterQuery(string q, string? expected) => Assert.Equal(expected, TitleLookup.ShorterQuery(q));

    [Fact]
    public async Task Search_NoHits_TriesFewerWords()
    {
        // The disc label lost "Was My": the full search finds nothing, the shorter one does
        var handler = new FakeHandler { Answer = url => url.Contains("how%20green%20valley") ? "{\"d\":[]}" : Valley };
        var hits = await TitleLookup.SearchAsync(new HttpClient(handler), "How Green Valley");
        Assert.Equal(2, handler.Urls.Count);
        Assert.EndsWith("/h/how%20green.json", handler.Urls[1]);
        Assert.Equal("How Green Was My Valley", hits[0].Title);
    }

    [Fact]
    public async Task Search_Offline_GivesNothing()
    {
        var client = new HttpClient(new ThrowingHandler());
        Assert.Empty(await TitleLookup.SearchAsync(client, "Heat"));
    }

    private sealed class ThrowingHandler : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            throw new HttpRequestException("offline");
    }

    [Fact]
    public void FolderTitle_DropsCharactersWindowsRefuses() =>
        Assert.Equal("Star Wars Episode IV (1977)", new TitleSuggestion("Star Wars: Episode IV", "1977", "Movie", "tt0076759", "").FolderTitle);
}
