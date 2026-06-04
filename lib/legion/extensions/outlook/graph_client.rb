# frozen_string_literal: true

require 'json'

module Legion
  module Extensions
    module Outlook
      # Low-level Microsoft Graph HTTP helpers.
      #
      # Response contract (deliberately wider than Teams helper to support sendMail's 202):
      #   200 / 201 / 202  → parsed JSON body (or nil when body is empty)
      #   204 / 404        → nil (no content / not found — not an error)
      #   401 / 403        → raise (auth failure)
      #   other 4xx / 5xx  → raise
      #   anything else    → raise (defensive)
      module GraphClient
        GRAPH_BASE = 'https://graph.microsoft.com/v1.0'
        private_constant :GRAPH_BASE

        # Core response handler — the single place that decides success vs error.
        def handle_graph_response(response)
          case response.status
          when 200, 201, 202
            body = response.body
            return nil if body.nil? || body.empty?

            JSON.parse(body)
          when 204, 404
            nil
          when 401
            raise GraphError.new('Unauthorized', response.status, response.body)
          when 403
            raise GraphError.new('Forbidden', response.status, response.body)
          when 400..499
            raise GraphError.new('Client error', response.status, response.body)
          when 500..599
            raise GraphError.new('Server error', response.status, response.body)
          else
            raise GraphError.new('Unexpected status', response.status, response.body)
          end
        end

        # GET a single page at a Graph-relative path.
        def graph_get(path, params: {})
          response = graph_connection.get("#{GRAPH_BASE}/#{path}") do |req|
            req.params.merge!(params) unless params.empty?
          end
          handle_graph_response(response)
        end

        # Walk @odata.nextLink pages, collecting all items.  Bounded by max_pages.
        def graph_paginate(path, params: {}, max_pages: 20)
          results = []
          data    = graph_get(path, params: params)
          pages   = 0

          while data
            results.concat(Array(data['value']))
            next_link = data['@odata.nextLink']
            pages += 1
            break unless next_link && pages < max_pages

            data = graph_get_url(next_link)
          end

          results
        end

        # POST JSON to a Graph-relative path.
        def graph_post(path, body:)
          response = graph_connection.post("#{GRAPH_BASE}/#{path}") do |req|
            req.headers['Content-Type'] = 'application/json'
            req.body = body.to_json
          end
          handle_graph_response(response)
        end

        private

        # GET an absolute URL (used for @odata.nextLink which is already a full URL).
        def graph_get_url(url)
          response = graph_connection.get(url)
          handle_graph_response(response)
        end
      end

      # Raised for all non-success Graph responses.
      class GraphError < StandardError
        attr_reader :status, :body

        def initialize(message, status, body = nil)
          @status = status
          @body   = body
          super("#{message} (HTTP #{status})")
        end
      end
    end
  end
end
