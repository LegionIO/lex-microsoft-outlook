# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Outlook::GraphClient do
  # Create a minimal test host that includes the module and provides
  # a stub graph_connection so we can inject fake responses.
  subject(:host) do
    Class.new do
      include Legion::Extensions::Outlook::GraphClient

      attr_accessor :stubbed_connection

      def graph_connection
        stubbed_connection
      end
    end.new
  end

  def fake_response(status, body = nil)
    instance_double(
      Faraday::Response,
      status: status,
      body:   body
    )
  end

  describe '#handle_graph_response' do
    # -----------------------------------------------------------------------
    # 202-inclusive success set — explicitly asserted per acceptance criteria
    # -----------------------------------------------------------------------
    context 'when status is 200' do
      it 'returns the parsed body' do
        response = fake_response(200, '{"id":"abc"}')
        expect(host.handle_graph_response(response)).to eq('id' => 'abc')
      end
    end

    context 'when status is 201' do
      it 'returns the parsed body' do
        response = fake_response(201, '{"id":"new"}')
        expect(host.handle_graph_response(response)).to eq('id' => 'new')
      end
    end

    context 'when status is 202' do
      it 'returns the parsed body (202 is success, e.g. sendMail)' do
        response = fake_response(202, '{"status":"accepted"}')
        expect(host.handle_graph_response(response)).to eq('status' => 'accepted')
      end

      it 'returns nil when the body is empty (202 with no body)' do
        response = fake_response(202, '')
        expect(host.handle_graph_response(response)).to be_nil
      end
    end

    # -----------------------------------------------------------------------
    # nil-returning statuses
    # -----------------------------------------------------------------------
    context 'when status is 204' do
      it 'returns nil (no content)' do
        response = fake_response(204, '')
        expect(host.handle_graph_response(response)).to be_nil
      end
    end

    context 'when status is 404' do
      it 'returns nil (not found — not an error)' do
        response = fake_response(404, '{"error":"not found"}')
        expect(host.handle_graph_response(response)).to be_nil
      end
    end

    # -----------------------------------------------------------------------
    # Error-raising statuses
    # -----------------------------------------------------------------------
    context 'when status is 401' do
      it 'raises GraphError' do
        response = fake_response(401, '{"error":"unauthorized"}')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    context 'when status is 403' do
      it 'raises GraphError' do
        response = fake_response(403, '{"error":"forbidden"}')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    context 'when status is 400' do
      it 'raises GraphError (client 4xx)' do
        response = fake_response(400, '{"error":"bad request"}')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    context 'when status is 429' do
      it 'raises GraphError (client 4xx — throttled)' do
        response = fake_response(429, '{"error":"throttled"}')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    context 'when status is 500' do
      it 'raises GraphError (server 5xx)' do
        response = fake_response(500, 'Internal Server Error')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    context 'when status is 503' do
      it 'raises GraphError (server 5xx)' do
        response = fake_response(503, 'Service Unavailable')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    context 'when status is unexpected (e.g. 302)' do
      it 'raises GraphError (defensive else branch)' do
        response = fake_response(302, '')
        expect { host.handle_graph_response(response) }
          .to raise_error(Legion::Extensions::Outlook::GraphError)
      end
    end

    # -----------------------------------------------------------------------
    # GraphError carries status and body for upstream handling
    # -----------------------------------------------------------------------
    it 'attaches the HTTP status to the raised error' do
      response = fake_response(401, 'unauth')
      error = nil
      begin
        host.handle_graph_response(response)
      rescue Legion::Extensions::Outlook::GraphError => e
        error = e
      end
      expect(error.status).to eq(401)
    end
  end

  describe '#graph_paginate' do
    let(:conn) { instance_double(Faraday::Connection) }

    before { host.stubbed_connection = conn }

    it 'collects items across pages and stops at @odata.nextLink exhaustion' do
      page1 = fake_response(200, '{"value":[{"id":"1"}],"@odata.nextLink":"https://graph.microsoft.com/v1.0/next"}')
      page2 = fake_response(200, '{"value":[{"id":"2"}]}')

      allow(conn).to receive(:get).with('https://graph.microsoft.com/v1.0/me/messages').and_yield(
        instance_double(Faraday::Request, params: {})
      ).and_return(page1)
      allow(conn).to receive(:get).with('https://graph.microsoft.com/v1.0/next').and_return(page2)

      result = host.graph_paginate('me/messages')
      expect(result.map { |m| m['id'] }).to eq(%w[1 2])
    end

    it 'respects max_pages to prevent infinite loops' do
      always_next = fake_response(200, '{"value":[{"id":"x"}],"@odata.nextLink":"https://graph.microsoft.com/v1.0/next"}')
      allow(conn).to receive(:get).and_return(always_next)

      result = host.graph_paginate('me/messages', max_pages: 3)
      expect(result.size).to eq(3)
    end
  end
end
