# frozen_string_literal: true

require 'json'
require 'legion/extensions/microsoft/outlook/errors'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Helpers
          # Low-level Microsoft Graph HTTP helpers.
          #
          # Response contract (deliberately wider than the Teams helper to
          # support sendMail's 202):
          #   200 / 201 / 202  → parsed JSON body (or nil when body is empty)
          #   204 / 404        → nil (no content / not found — not an error)
          #   401 / 403        → raise GraphError (auth failure)
          #   other 4xx / 5xx  → raise GraphError
          #   anything else    → raise GraphError (defensive)
          #
          # Every runner routes through graph_get / graph_paginate / graph_post
          # so this single handler is the only place success-vs-error is decided.
          # This guards BOTH failure modes of the 1.9.41 bug cluster: a false
          # failure (raising on 202) and a false success (returning a raw body
          # off a bare connection on a 4xx/5xx).
          module GraphClient
            GRAPH_BASE = 'https://graph.microsoft.com/v1.0'

            # Core response handler — the single place that decides success vs error.
            def handle_graph_response(response)
              case response.status
              when 200, 201, 202
                body = response.body
                return nil if body.nil? || body.empty?

                ::JSON.parse(body)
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

            # Walk @odata.nextLink pages, collecting all items. Bounded by max_pages.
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

            # GET an absolute URL (used for @odata.nextLink which is a full URL).
            def graph_get_url(url)
              response = graph_connection.get(url)
              handle_graph_response(response)
            end
          end
        end
      end
    end
  end
end
