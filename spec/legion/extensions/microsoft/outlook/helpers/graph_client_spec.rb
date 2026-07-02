# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Helpers::GraphClient do
  subject(:host) do
    Class.new do
      include Legion::Extensions::Microsoft::Outlook::Helpers::GraphClient

      attr_accessor :stubbed_connection

      def graph_connection
        stubbed_connection
      end
    end.new
  end

  def fake_response(status, body = nil)
    instance_double(Faraday::Response, status: status, body: body)
  end

  describe '#handle_graph_response' do
    # 202-inclusive success set (issue #5 false-failure guard).
    {
      200 => '{"id":"abc"}',
      201 => '{"id":"new"}',
      202 => '{"status":"accepted"}'
    }.each do |status, body|
      it "returns the parsed body for #{status}" do
        expect(host.handle_graph_response(fake_response(status, body))).to be_a(Hash)
      end
    end

    it 'returns nil for a 202 with an empty body (sendMail)' do
      expect(host.handle_graph_response(fake_response(202, ''))).to be_nil
    end

    it 'returns nil for 204 (no content)' do
      expect(host.handle_graph_response(fake_response(204, ''))).to be_nil
    end

    it 'returns nil for 404 (not found is not an error)' do
      expect(host.handle_graph_response(fake_response(404, '{"error":"nf"}'))).to be_nil
    end

    [400, 401, 403, 429, 500, 503, 302].each do |status|
      it "raises GraphError for #{status}" do
        expect { host.handle_graph_response(fake_response(status, 'x')) }
          .to raise_error(Legion::Extensions::Microsoft::Outlook::GraphError)
      end
    end

    it 'attaches the HTTP status to the raised error' do
      error = nil
      begin
        host.handle_graph_response(fake_response(401, 'unauth'))
      rescue Legion::Extensions::Microsoft::Outlook::GraphError => e
        error = e
      end
      expect(error.status).to eq(401)
    end
  end

  describe '#graph_paginate' do
    let(:conn) { instance_double(Faraday::Connection) }

    before { host.stubbed_connection = conn }

    it 'collects items across pages and stops at nextLink exhaustion' do
      page1 = fake_response(200, '{"value":[{"id":"1"}],"@odata.nextLink":"https://graph.microsoft.com/v1.0/next"}')
      page2 = fake_response(200, '{"value":[{"id":"2"}]}')
      allow(conn).to receive(:get).with('https://graph.microsoft.com/v1.0/me/messages')
                                  .and_yield(instance_double(Faraday::Request, params: {})).and_return(page1)
      allow(conn).to receive(:get).with('https://graph.microsoft.com/v1.0/next').and_return(page2)

      expect(host.graph_paginate('me/messages').map { |m| m['id'] }).to eq(%w[1 2])
    end

    it 'respects max_pages to prevent infinite loops' do
      always_next = fake_response(200, '{"value":[{"id":"x"}],"@odata.nextLink":"https://graph.microsoft.com/v1.0/next"}')
      allow(conn).to receive(:get).and_return(always_next)
      expect(host.graph_paginate('me/messages', max_pages: 3).size).to eq(3)
    end
  end
end
